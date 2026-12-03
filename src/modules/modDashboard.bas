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
Public Const SHEET_DB_VERTRAG As String = "DB_Vertrag"
Public Const SHEET_DB_PROJEKT As String = "DB_Projekt"
Public Const NAME_V_SEL As String = "DB_V_SEL"      ' Auswahlzelle Vertrags-Dashboard
Public Const NAME_P_SEL As String = "DB_P_SEL"      ' Auswahlzelle Projekt-Dashboard
Public Const SHEET_DB_MITARBEITER As String = "DB_Mitarbeiter"
Public Const NAME_A_SEL As String = "DB_A_SEL"      ' Auswahlzelle Mitarbeiter-Dashboard
Private Const PFX_A As String = "DB_A_"
Private Const PFX_V As String = "DB_V_"
Private Const PFX_P As String = "DB_P_"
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
    Dim blatt As String
    On Error GoTo EH
    blatt = SHEET_DB_MANAGEMENT
    BuildManagement
    blatt = SHEET_DB_VERTRAG
    BuildVertrag
    blatt = SHEET_DB_PROJEKT
    BuildProjekt
    blatt = SHEET_DB_MITARBEITER
    BuildMitarbeiter
    BuildAll = "OK: Dashboards " & SHEET_DB_MANAGEMENT & ", " & SHEET_DB_VERTRAG & ", " & SHEET_DB_PROJEKT & ", " & _
               SHEET_DB_MITARBEITER & " aufgebaut" & vbLf
    Exit Function
EH:
    BuildAll = "FEHLER: Dashboard " & blatt & " (Schritt " & mSchritt & "): " & Err.Number & " - " & _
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
    mSchritt = "Leeren": ClearSheet ws, PFX
    mSchritt = "Layout": LayoutBasics ws
    mSchritt = "Hilfsbereiche": Helpers ws
    mSchritt = "Kopf": Header ws
    mSchritt = "Kacheln": Kacheln ws
    mSchritt = "Termine": Termine ws
    mSchritt = "Jahresziele": Jahresziele ws
    mSchritt = "Toplisten": Toplisten ws
    mSchritt = "Diagramme": Diagramme ws
    mSchritt = "Druck": Druck ws, ROW_TOP_KLEIN + 5, modText.T("DB_M_TITEL"), ROW_TOP_RISIKO - 2
    mSchritt = "Schutz"
    ws.Cells.Locked = True
    ws.Range(C_F_ART & "," & C_F_VERANTW & "," & C_F_LIEF).Locked = False
    If Not modConfig.GetBool("DEV_MODUS", False) Then modApp.ProtectSheet ws
    mSchritt = "Navigation": modUI.EnsureNavButtons
    mSchritt = ""
End Sub

Private Sub ClearSheet(ByVal ws As Worksheet, ByVal pfxName As String)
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
        If Left$(nm.Name, Len(pfxName)) = pfxName Then nm.Delete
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
             ",IF(a_=""GRUEN"",UNICHAR(9675)&" & Q(" " & modText.T("LST_AMPEL_GRUEN")) & _
             ",IF(a_=""NA""," & Q(modText.T("LST_AMPEL_NA")) & ",""""))))))"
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
    ' Verantwortlich je Zeile von tbl_Kennzahl: Vertragsverantwortlicher, sonst Verantwortlicher des Projekts
    ' (Rueckgabespalten mit &"" - leere Zellen sonst als 0)
    ws.Range("AG4").Value = "Verantwortlich"
    SetF ws, "AG5", "LET(v_,XLOOKUP(" & K(COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & _
                    TC(T_VERTRAG, COL_VERTRAGSVERANTW) & "&"""",""""),p_,XLOOKUP(" & K(COL_PROJEKT_ID) & "&""""," & _
                    TC(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID) & "&""""," & TC(T_PROJEKT_KENNZAHL, COL_VERANTWORTLICHER) & _
                    "&"""",""""),IF(TRIM(v_)="""",TRIM(p_),TRIM(v_)))"
    AddSpillName ws, PFX & "H_VERANTW", "AG5"
    ws.Range("AE4").Value = "Liste Verantwortlich"
    SetF ws, "AE5", "IFERROR(SORT(UNIQUE(FILTER(" & PFX & "H_VERANTW," & PFX & "H_VERANTW<>""""))),"""")"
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
        "*IF(" & PFX & "F_VERANTW="""",1,--(" & PFX & "H_VERANTW=" & PFX & "F_VERANTW&""""))"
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

' Zeile 12: Jahresziele je Vertrag und Person (tbl_MA_Jahr, Kap. 13.12b) ueber die gefilterten Vertraege
Private Sub Jahresziele(ByVal ws As Worksheet)
    Dim summe As String, mz As String, cnt As String
    summe = "SUM(" & MaskeN() & "*SUMIFS(" & TC(T_MA_JAHR, "{C}") & "," & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & _
            K(COL_VERTRAG_ID) & "))"
    ' Maske je Zeile von tbl_MA_Jahr: Vertrag gehoert zur Auswahl
    mz = "XLOOKUP(" & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & K(COL_VERTRAG_ID) & "," & MaskeN() & ",0)"
    SetF ws, "B12", "LET(y_,MAX(" & TC(T_MA_JAHR, COL_JAHR) & ")," & Q(modText.T("DB_JZ_TITEL")) & _
         "&IF(y_=0,"""","" ""&y_))"
    ws.Range("B12").Font.Bold = True
    ws.Range("D12").Value = modText.T("SP_ZIEL_PT")
    SetF ws, "E12", Replace(summe, "{C}", COL_ZIEL_PT), PFX & "K_JZ_ZIEL", "#,##0"
    ws.Range("F12").Value = modText.T("SP_FC_PT_JAHR")
    SetF ws, "G12", Replace(summe, "{C}", COL_FC_PT), PFX & "K_JZ_FC", "#,##0"
    ws.Range("H12").Value = modText.T("SP_FC_QUOTE_ZIEL")
    SetF ws, "I12", "IF(" & PFX & "K_JZ_ZIEL=0,""""," & PFX & "K_JZ_FC/" & PFX & "K_JZ_ZIEL)", PFX & "K_JZ_QUOTE", "0%"
    ' gelbe/rote Ziele (Vertrag+Person) mit Hochrechnung unter bzw. ueber dem Ziel
    cnt = "IFERROR(SUM(" & mz & "*((" & TC(T_MA_JAHR, COL_AMPEL) & "=""GELB"")+(" & TC(T_MA_JAHR, COL_AMPEL) & _
          "=""ROT""))*IFERROR((" & TC(T_MA_JAHR, COL_QUOTE) & "{OP}1)*(" & TC(T_MA_JAHR, COL_QUOTE) & "<>""""),0)),0)"
    ws.Range("J12").Value = modText.T("DB_JZ_UNTER")
    SetF ws, "K12", Replace(cnt, "{OP}", "<"), PFX & "K_JZ_UNTER", "0"
    ws.Range("L12").Value = modText.T("DB_JZ_UEBER")
    SetF ws, "M12", Replace(cnt, "{OP}", ">"), PFX & "K_JZ_UEBER", "0"
    ws.Range("D12,F12,H12,J12,L12").HorizontalAlignment = xlRight
    ws.Range("D12,F12,H12,J12,L12").Font.Color = RGB(118, 118, 118)
    ws.Range("E12,G12,I12,K12,M12").Font.Bold = True
    ws.Range("E12,G12,I12,K12,M12").HorizontalAlignment = xlLeft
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
Private Function TopFormel(ByVal bed As String, ByVal x As String, ByVal schluessel As String, ByVal n As Long, _
                           Optional ByVal maske As String = "") As String
    Dim sortiert As String
    If Len(maske) = 0 Then maske = MaskeN()
    sortiert = "SORTBY(FILTER(" & x & ",m_),FILTER(" & schluessel & ",m_),-1,FILTER(" & K(COL_VERTRAG_ID) & ",m_),1)"
    If n > 0 Then sortiert = "TAKE(" & sortiert & "," & n & ")"
    TopFormel = "LET(m_," & maske & "*(" & bed & "),IF(SUM(m_)=0," & Q(modText.T("DB_KEINE")) & "," & sortiert & "))"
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
    AddSerie ch, modListen.AmpelText("ROT"), PFX & "C_ROT", PFX & "C_ART", RGB(192, 0, 0)
    AddSerie ch, modListen.AmpelText("GELB"), PFX & "C_GELB", PFX & "C_ART", RGB(255, 192, 0)
    AddSerie ch, modListen.AmpelText("GRAU"), PFX & "C_GRAU", PFX & "C_ART", RGB(166, 166, 166)
    AddSerie ch, modListen.AmpelText("GRUEN"), PFX & "C_GRUEN", PFX & "C_ART", RGB(112, 173, 71)
    ch.ChartType = xlBarStacked
    Achse ch, "0", 1

    Set ch = NewChart(ws, ws.Range("H13:M29"), "chtProjekte", modText.T("DB_C_PROJEKTE"))
    AddSerie ch, modText.T("SP_BUDGET_EUR"), PFX & "C_PROJ_BUDGET", PFX & "C_PROJ", RGB(191, 191, 191)
    AddSerie ch, modText.T("SP_FC_EUR"), PFX & "C_PROJ_FC", PFX & "C_PROJ", RGB(68, 114, 196)
    ch.ChartType = xlBarClustered
    Achse ch, "#,##0"

    Set ch = NewChart(ws, ws.Range("B31:M46"), "chtVerlauf", modText.T("DB_C_VERLAUF"))
    AddSerie ch, modText.T("SP_FC_EUR"), PFX & "C_DAT_FC", PFX & "C_DAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("SP_BUDGET_EUR"), PFX & "C_DAT_BUDGET", PFX & "C_DAT", RGB(127, 127, 127)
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
    pre = "='" & ThisWorkbook.Name & "'!"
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

Private Sub Druck(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal title As String, ByVal breakRow As Long, _
                  Optional ByVal breakRow2 As Long = 0)
    On Error Resume Next   ' ohne installierten Drucker kann PageSetup scheitern - Dashboard bleibt nutzbar
    ws.PageSetup.PrintArea = "$B$1:$M$" & lastRow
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
        .CenterFooter = "&8" & title & " - &P/&N"
    End With
    ' Seite 1: Kopf, Kacheln, Termine, Diagramme; Seite 2: Toplisten (Ueberschrift nicht von der Tabelle trennen)
    ws.ResetAllPageBreaks
    If breakRow > 0 Then ws.HPageBreaks.Add Before:=ws.Range("A" & breakRow)
    If breakRow2 > 0 Then ws.HPageBreaks.Add Before:=ws.Range("A" & breakRow2)
End Sub

' PDF eines Dashboards im Unterordner Export neben der Arbeitsmappe; Rueckgabe: Pfad
Public Function ExportPdf(ByVal sheetName As String, Optional ByVal zusatz As String = "") As String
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
    If Len(zusatz) > 0 Then zusatz = "_" & SafeFileName(zusatz)
    If VarType(stand) = vbDate Then
        path = folder & "\" & sheetName & zusatz & "_" & Format$(stand, "yyyy-mm-dd") & ".pdf"
    Else
        path = folder & "\" & sheetName & zusatz & "_" & Format$(Now, "yyyy-mm-dd") & ".pdf"
    End If
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, Quality:=xlQualityStandard, _
                           IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    ExportPdf = path
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", Chr$(34), "<", ">", "|")
        s = Replace(s, CStr(c), "-")
    Next c
    SafeFileName = s
End Function

' Auswahl eines Dashboards setzen (Drilldown)
Public Sub SetAuswahl(ByVal nm As String, ByVal wert As String)
    ThisWorkbook.Names(nm).RefersToRange.Value = wert
End Sub

Public Function Auswahl(ByVal nm As String) As String
    On Error Resume Next
    Auswahl = CStr(ThisWorkbook.Names(nm).RefersToRange.Value)
End Function

'==============================================================================
' Phase 8b: Vertrags-Dashboard (Kap. 16.6) und Projekt-Dashboard (Kap. 16.4)
' Auswahl per Dropdown (DB_V_SEL / DB_P_SEL) oder Drilldown (Doppelklick, modNavigation).
'==============================================================================

' Wert der Auswahl aus einer Tabelle; leere Zelle bleibt leer (nicht 0)
Private Function WertF(ByVal tableName As String, ByVal keyCol As String, ByVal col As String, ByVal sel As String) As String
    WertF = "LET(x_,XLOOKUP(" & sel & "," & TC(tableName, keyCol) & "," & TC(tableName, col) & ",""""),IF(x_="""","""",x_))"
End Function

' Zahl der Auswahl (leer = 0), fuer Rechnungen in Diagrammdaten
Private Function ZahlV(ByVal col As String) As String
    ZahlV = "XLOOKUP(" & NAME_V_SEL & "," & K(COL_VERTRAG_ID) & "," & K(col) & ",0)"
End Function

' Rohwert der Auswahl (Bezug; leere Zelle ergibt ="" wahr), fuer Pruefungen auf fehlende Werte
Private Function RohV(ByVal col As String) As String
    RohV = "XLOOKUP(" & NAME_V_SEL & "," & K(COL_VERTRAG_ID) & "," & K(col) & ","""")"
End Function

Private Function JaNein(ByVal f As String) As String
    JaNein = "LET(o_," & f & ",IF(o_=TRUE," & Q(modText.T("LST_JA")) & ",IF(o_=FALSE," & Q(modText.T("LST_NEIN")) & _
             ",o_&"""")))"
End Function

Private Function FM(ByVal col As String) As String
    FM = TC(T_FORECAST_MONAT, col)
End Function

' Zeilen des gewaehlten Vertrags aus tbl_Forecast_Monat, nach Periode sortiert; ohne Zeilen #NV
Private Function FMS(ByVal expr As String) As String
    FMS = "LET(f_," & FM(COL_VERTRAG_ID) & "=" & NAME_V_SEL & ",IFERROR(SORTBY(FILTER(" & expr & ",f_),FILTER(" & _
          FM(COL_PERIODE) & ",f_),1),NA()))"
End Function

Private Function MonatsendeFM() As String
    MonatsendeFM = "DATE(INT(" & FM(COL_PERIODE) & "/100),MOD(" & FM(COL_PERIODE) & ",100)+1,0)"
End Function

Private Sub Titel(ByVal ws As Worksheet, ByVal caption As String)
    With ws.Range("B1")
        .Value = caption
        .Font.Size = 18
        .Font.Bold = True
    End With
End Sub

' Beschriftung und Formel (Label links, Wert rechts daneben)
Private Sub Feld(ByVal ws As Worksheet, ByVal addr As String, ByVal label As String, ByVal f As String, _
                 Optional ByVal fmt As String = "", Optional ByVal nm As String = "")
    With ws.Range(addr)
        .Value = label
        .Font.Color = RGB(89, 89, 89)
    End With
    SetF ws, ws.Range(addr).Offset(0, 1).Address(False, False), f, nm, fmt
    ws.Range(addr).Offset(0, 1).HorizontalAlignment = xlLeft
    ws.Range(addr).Offset(0, 1).Font.Bold = True
End Sub

' Kachel mit Hauptwert (Zeile 2) und zwei Nebenwerten (Zeile 3, Beschriftung Zeile 4)
Private Sub Kachel2(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String, _
                    ByVal f1 As String, ByVal fmt1 As String, ByVal nm1 As String, _
                    Optional ByVal f2 As String = "", Optional ByVal fmt2 As String = "", Optional ByVal nm2 As String = "", _
                    Optional ByVal lbl2 As String = "", Optional ByVal f3 As String = "", Optional ByVal fmt3 As String = "", _
                    Optional ByVal nm3 As String = "", Optional ByVal lbl3 As String = "")
    Dim r As Range
    Kachel ws, addr, caption
    Set r = ws.Range(addr)
    SetF ws, r.Cells(2, 1).Address(False, False), f1, nm1, fmt1
    If Len(f2) > 0 Then
        SetF ws, r.Cells(3, 1).Address(False, False), f2, nm2, fmt2
        r.Cells(4, 1).Value = lbl2
    End If
    If Len(f3) > 0 Then
        SetF ws, r.Cells(3, 2).Address(False, False), f3, nm3, fmt3
        r.Cells(4, 2).Value = lbl3
    End If
    r.Rows(3).HorizontalAlignment = xlLeft
End Sub

' Auswahlzelle C3 mit Dropdown aus einem Ueberlaufbereich; alter Wert bleibt erhalten
Private Sub AuswahlZelle(ByVal ws As Worksheet, ByVal label As String, ByVal selName As String, ByVal listFormula As String, _
                         ByVal pfxName As String, ByVal alt As String)
    ws.Range("B3").Value = label
    ws.Range("B3").HorizontalAlignment = xlRight
    AddName selName, "=" & ws.Name & "!$C$3"
    SetF ws, "AD5", listFormula
    AddSpillName ws, pfxName & "L_SEL", "AD5"
    FilterZelle ws, "C3", pfxName & "L_SEL"
    ws.Range("C3").Font.Bold = True
    If Len(alt) > 0 Then ws.Range("C3").Value = alt
End Sub

Private Sub Schutz(ByVal ws As Worksheet)
    ws.Cells.Locked = True
    ws.Range("C3").Locked = False
    If Not modConfig.GetBool("DEV_MODUS", False) Then modApp.ProtectSheet ws
End Sub

'------------------------------------------------------------------------------
' Vertrags-Dashboard
'------------------------------------------------------------------------------

Public Sub BuildVertrag()
    Dim ws As Worksheet, alt As String
    Set ws = ThisWorkbook.Worksheets(SHEET_DB_VERTRAG)
    alt = Auswahl(NAME_V_SEL)
    mSchritt = "Blattschutz": modApp.UnprotectSheet ws
    mSchritt = "Leeren": ClearSheet ws, PFX_V
    mSchritt = "Layout": LayoutBasics ws
    mSchritt = "Kopf": VertragKopf ws, alt
    mSchritt = "Kacheln": VertragKacheln ws
    mSchritt = "Hilfsbereiche": VertragHelpers ws
    mSchritt = "Diagramme": VertragDiagramme ws
    mSchritt = "Tabellen": VertragTabellen ws
    mSchritt = "Jahresverlauf": VertragJahr ws
    mSchritt = "Druck": Druck ws, 120, modText.T("DB_V_TITEL"), 52, 91
    mSchritt = "Schutz": Schutz ws
    mSchritt = ""
End Sub

' Summe einer Spalte von tbl_MA_Jahr ueber die Personen des gewaehlten Vertrags ("" ohne Jahresziel)
Private Function MJS(ByVal col As String) As String
    MJS = "IF(COUNTIF(" & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & NAME_V_SEL & ")=0,"""",SUMIFS(" & TC(T_MA_JAHR, col) & _
          "," & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & NAME_V_SEL & "))"
End Function

Private Function VW(ByVal col As String) As String
    VW = WertF(T_KENNZAHL, COL_VERTRAG_ID, col, NAME_V_SEL)
End Function

Private Function VWV(ByVal col As String) As String
    VWV = WertF(T_VERTRAG, COL_VERTRAG_ID, col, NAME_V_SEL)
End Function

Private Sub VertragKopf(ByVal ws As Worksheet, ByVal alt As String)
    Titel ws, modText.T("DB_V_TITEL")
    AuswahlZelle ws, modText.T("DB_V_AUSWAHL"), NAME_V_SEL, "IFERROR(SORT(FILTER(" & K(COL_VERTRAG_ID) & "," & _
                 K(COL_VERTRAG_ID) & "<>"""")),"""")", PFX_V, alt
    SetF ws, "D3", VW(COL_BEZEICHNUNG)
    ws.Range("D3").Font.Bold = True
    ws.Range("D3").Font.Size = 12
    ws.Range("H3").Value = modText.T("DB_DATENSTAND")
    ws.Range("H3").HorizontalAlignment = xlRight
    SetF ws, "I3", VW(COL_DATENSTAND), , "dd.mm.yyyy"
    SetF ws, "K3", AmpelF(VW(COL_AMPEL))
    ws.Range("K3").Font.Bold = True
    modListen.AmpelFormat ws.Range("K3")
    SetF ws, "AE5", VW(COL_AMPEL), PFX_V & "K_AMPEL"

    Feld ws, "B5", modText.T("DB_V_VERTRAGSNR"), VWV(COL_VERTRAGSNR)
    Feld ws, "B6", modText.T("SP_SAP_BESTELLUNG"), "LET(a_,XLOOKUP(" & NAME_V_SEL & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & _
         TC(T_VERTRAG, COL_SAP_EBELN) & ","""")&"""",b_,XLOOKUP(" & NAME_V_SEL & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & _
         TC(T_VERTRAG, COL_SAP_EBELP) & ","""")&"""",IF(b_="""",a_,a_&""/""&b_))"
    Feld ws, "B7", modText.T("SP_PROJEKT"), VW(COL_PROJEKT_ID)
    Feld ws, "B8", modText.T("SP_LIEFERANT"), VW(COL_LIEFERANT_ID)
    Feld ws, "E5", modText.T("SP_ART"), VW(COL_VERTRAGSART)
    Feld ws, "E6", modText.T("SP_STATUS"), VW(COL_STATUS)
    Feld ws, "E7", modText.T("SP_START"), VW(COL_START), "dd.mm.yyyy"
    Feld ws, "E8", modText.T("SP_ENDE"), VW(COL_ENDE), "dd.mm.yyyy"
    Feld ws, "H5", modText.T("DB_V_VERL_OPTION"), JaNein(VWV(COL_VERL_OPTION))
    Feld ws, "H6", modText.T("SP_VERL_BEDARF"), VWV(COL_VERL_BEDARF)
    Feld ws, "H7", modText.T("DB_V_KUEND_FRIST"), VWV(COL_KUEND_FRIST_TAGE), "0"
    Feld ws, "H8", modText.T("SP_ENTSCHEIDUNG_BIS"), VW(COL_ENTSCHEIDUNG_BIS), "dd.mm.yyyy", PFX_V & "K_" & COL_ENTSCHEIDUNG_BIS
    Feld ws, "K5", modText.T("DB_V_PROJEKTLEITER"), VWV(COL_PROJEKTLEITER)
    Feld ws, "K6", modText.T("DB_V_VERANTWORTLICH"), VWV(COL_VERTRAGSVERANTW)
    Feld ws, "K7", modText.T("DB_V_MAX_PT"), VWV(COL_MAX_PT), "#,##0.0"
    Feld ws, "K8", modText.T("DB_V_MAX_EUR"), VWV(COL_MAX_EUR), "#,##0"
    ' Jahresziel des Jahres von D (Kap. 13a)
    ' Jahresziel des Vertrags = Summe ueber seine Personen, zum letzten Buchungstag (tbl_MA_Jahr, Kap. 13.12b)
    Feld ws, "H9", modText.T("DB_V_JAHRESZIEL"), MJS(COL_ZIEL_PT), "#,##0.0", PFX_V & "K_MJ_ZIEL"
    Feld ws, "K9", modText.T("DB_V_JAHR_FC"), MJS(COL_FC_PT), "#,##0.0", PFX_V & "K_MJ_FC"
    Feld ws, "B10", modText.T("SP_MITARBEITER"), VW(COL_MA_NAMEN)
    Feld ws, "B11", modText.T("SP_AMPEL_GRUND"), VW(COL_AMPEL_GRUND)
    ws.Range("C10:C11").Font.Bold = False
End Sub

Private Sub VertragKacheln(ByVal ws As Worksheet)
    Dim n As String
    n = PFX_V & "K_"
    Kachel2 ws, "B13:C16", modText.T("DB_V_K_PT"), VW(COL_VERBRAUCH_PT_PCT), "0.0%", n & COL_VERBRAUCH_PT_PCT, _
            VW(COL_IST_PT), "#,##0.0", n & COL_IST_PT, modText.T("SP_IST_PT"), _
            VW(COL_BUDGET_PT), "#,##0.0", n & COL_BUDGET_PT, modText.T("SP_BUDGET_PT")
    Kachel2 ws, "D13:E16", modText.T("DB_V_K_EUR"), VW(COL_VERBRAUCH_EUR_PCT), "0.0%", n & COL_VERBRAUCH_EUR_PCT, _
            VW(COL_IST_EUR), "#,##0", n & COL_IST_EUR, modText.T("DB_V_IST_EUR"), _
            VW(COL_BUDGET_EUR), "#,##0", n & COL_BUDGET_EUR, modText.T("SP_BUDGET_EUR")
    Kachel2 ws, "F13:G16", modText.T("DB_V_K_ZEIT"), VW(COL_ZEIT_PCT), "0.0%", n & COL_ZEIT_PCT, _
            VW(COL_BURN_INDEX), "0.00", n & COL_BURN_INDEX, modText.T("SP_BURN_INDEX"), _
            VW(COL_SOLL_PT), "#,##0.0", "", modText.T("DB_V_SOLL_PT")
    Kachel2 ws, "H13:I16", modText.T("DB_V_K_REST"), VW(COL_REST_PT), "#,##0.0", n & COL_REST_PT, _
            VW(COL_REST_EUR), "#,##0", n & COL_REST_EUR, modText.T("DB_V_REST_EUR"), _
            VW(COL_REST_KT), "0", "", modText.T("SP_TAGE_ENDE")
    Kachel2 ws, "J13:K16", modText.T("DB_V_K_FC"), VW(COL_FC_PT_ENDE), "#,##0.0", n & COL_FC_PT_ENDE, _
            VW(COL_FC_EUR_ENDE), "#,##0", n & COL_FC_EUR_ENDE, modText.T("SP_FC_EUR"), _
            VW(COL_FC_ABW_PCT), "+0.0%;-0.0%;0.0%", "", modText.T("SP_FC_ABW_PCT")
    Kachel2 ws, "L13:M16", modText.T("SP_REICHWEITE"), VW(COL_REICHWEITE_DATUM), "dd.mm.yyyy", n & COL_REICHWEITE_DATUM, _
            VW(COL_RESTREICHWEITE_MONATE), "[>60]""> 60"";0.0", "", modText.T("SP_RESTREICHWEITE"), _
            VW(COL_RATE_FC), "0.0000", n & COL_RATE_FC, modText.T("SP_RATE_FC")
    ws.Range("L17").Value = modText.T("DB_V_REICHWEITE_HINWEIS")
    ws.Range("L17").Font.Size = 8
    ws.Range("L17").Font.Color = RGB(118, 118, 118)
End Sub

Private Sub VertragHelpers(ByVal ws As Worksheet)
    Dim anschluss As String, me_ As String, sn As String
    ws.Range("P4").Resize(1, 10).Value = Array("Monat", "Ist kum", "FC kum", "FC min", "FC max", "Soll", "Budget", "Max", _
                                               "Ist PT", "FC PT")
    ws.Range("P5").Resize(400, 1).NumberFormat = "dd.mm.yyyy"
    me_ = MonatsendeFM()
    SetF ws, "P5", FMS(me_)
    AddSpillName ws, PFX_V & "C_MONAT", "P5"
    SetF ws, "Q5", FMS("IF(" & FM(COL_TYP) & "=""IST""," & FM(COL_KUM_PT) & ",NA())")
    AddSpillName ws, PFX_V & "C_IST", "Q5"
    ' Forecast schliesst an die letzte Ist-Zeile an
    anschluss = "((" & FM(COL_TYP) & "=""FC"")+(" & FM(COL_TYP) & "=""IST"")*(" & FM(COL_PERIODE) & "=MAXIFS(" & _
                FM(COL_PERIODE) & "," & FM(COL_VERTRAG_ID) & "," & NAME_V_SEL & "," & FM(COL_TYP) & ",""IST"")))"
    SetF ws, "R5", FMS("IF(" & anschluss & "," & FM(COL_KUM_PT) & ",NA())")
    AddSpillName ws, PFX_V & "C_FC", "R5"
    SetF ws, "S5", FMS(Korridor(anschluss, COL_FC_PT_MIN))
    AddSpillName ws, PFX_V & "C_MIN", "S5"
    SetF ws, "T5", FMS(Korridor(anschluss, COL_FC_PT_MAX))
    AddSpillName ws, PFX_V & "C_MAX", "T5"
    SetF ws, "U5", FMS("LET(b_," & RohV(COL_BUDGET_PT) & ",s_," & RohV(COL_START) & ",e_," & RohV(COL_ENDE) & _
                       ",m_," & me_ & ",IF(OR(b_="""",s_="""",e_=""""),NA(),LET(x_,(IF(m_<e_,m_,e_)-s_+1)/(e_-s_+1)," & _
                       "b_*IF(x_>1,1,IF(x_<0,0,x_)))))")
    AddSpillName ws, PFX_V & "C_SOLL", "U5"
    SetF ws, "V5", FMS("LET(b_,XLOOKUP(" & NAME_V_SEL & "," & K(COL_VERTRAG_ID) & "," & K(COL_BUDGET_PT) & ",""""),IF(b_="""",NA()," & _
                       FM(COL_PERIODE) & "*0+b_))")
    AddSpillName ws, PFX_V & "C_BUDGET", "V5"
    SetF ws, "W5", FMS("LET(b_,XLOOKUP(" & NAME_V_SEL & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_MAX_PT) & _
                       ",""""),IF(b_="""",NA()," & FM(COL_PERIODE) & "*0+b_))")
    AddSpillName ws, PFX_V & "C_MAXPT", "W5"
    SetF ws, "X5", FMS("IF(" & FM(COL_TYP) & "=""IST""," & FM(COL_PT) & ",NA())")
    AddSpillName ws, PFX_V & "C_IST_PT", "X5"
    SetF ws, "Y5", FMS("IF(" & FM(COL_TYP) & "=""FC""," & FM(COL_PT) & ",NA())")
    AddSpillName ws, PFX_V & "C_FC_PT", "Y5"

    ' Prognoseverlauf aus den Snapshots des Vertrags
    ws.Range("Z4").Resize(1, 3).Value = Array("Datenstand", "FC PT", "Budget PT")
    ws.Range("Z5").Resize(400, 1).NumberFormat = "dd.mm.yyyy"
    sn = "LET(f_," & TC(T_SNAPSHOT, COL_VERTRAG_ID) & "=" & NAME_V_SEL & ",IFERROR(SORTBY(FILTER("
    SetF ws, "Z5", sn & TC(T_SNAPSHOT, COL_DATENSTAND) & ",f_),FILTER(" & TC(T_SNAPSHOT, COL_DATENSTAND) & ",f_),1),NA()))"
    AddSpillName ws, PFX_V & "C_SNAP", "Z5"
    SetF ws, "AA5", sn & TC(T_SNAPSHOT, COL_FC_PT_ENDE) & ",f_),FILTER(" & TC(T_SNAPSHOT, COL_DATENSTAND) & ",f_),1),NA()))"
    AddSpillName ws, PFX_V & "C_SNAP_FC", "AA5"
    SetF ws, "AB5", sn & TC(T_SNAPSHOT, COL_BUDGET_PT) & ",f_),FILTER(" & TC(T_SNAPSHOT, COL_DATENSTAND) & ",f_),1),NA()))"
    AddSpillName ws, PFX_V & "C_SNAP_BUDGET", "AB5"
    ws.Range("P:AE").EntireColumn.Hidden = True
End Sub

' Jahresziele des Vertrags (je Person, Summe) zum letzten Buchungstag: Kennzahlen, Tabelle je Person und Monatsverlauf
' (tbl_MA_Jahr_Monat, Summe ueber die Personen). Hilfsspalten AG..AL, Spezifikation reference_dashboard (DBV_JAHR).
Private Sub VertragJahr(ws As Worksheet)
    Dim y As String, f As String, ch As Chart, jzLet As String, keine As String
    keine = Q(modText.T("DB_KEINE"))
    ws.Range("AG4").Resize(1, 6).Value = Array("Monat", "Ist kum", "FC kum", "FC 4W kum", "Ziel", "Soll")
    ws.Range("AG5").Resize(12, 1).NumberFormat = "dd.mm.yyyy"
    ' y_ = Jahr der Ziele des Vertrags, ps_ = Periode des letzten Buchungstags, p_ = 12 Perioden
    jzLet = "m_," & TC(T_MA_JAHR, COL_VERTRAG_ID) & "=" & NAME_V_SEL & ",n_,SUM(--m_),y_,IF(n_=0,YEAR(TODAY())," & _
         "MAX(FILTER(" & TC(T_MA_JAHR, COL_JAHR) & ",m_))),s_,IF(n_=0,0,MAX(FILTER(" & TC(T_MA_JAHR, COL_STICHTAG) & _
         ",m_))),ps_,YEAR(s_)*100+MONTH(s_),p_,y_*100+SEQUENCE(12),"
    f = "SUMIFS(" & TC(T_MA_JAHR_MONAT, "{C}") & "," & TC(T_MA_JAHR_MONAT, COL_VERTRAG_ID) & "," & NAME_V_SEL & "," & _
        TC(T_MA_JAHR_MONAT, COL_PERIODE) & ",p_)"
    SetF ws, "AG5", "LET(" & jzLet & "IF(n_=0,NA()+p_,EOMONTH(DATE(y_,SEQUENCE(12),1),0)))"
    AddSpillName ws, PFX_V & "C_J_MONAT", "AG5"
    SetF ws, "AH5", "LET(" & jzLet & "IF((n_=0)+(p_>ps_),NA()," & Replace(f, "{C}", COL_IST_KUM) & "))"
    AddSpillName ws, PFX_V & "C_J_IST", "AH5"
    SetF ws, "AI5", "LET(" & jzLet & "IF((n_=0)+(p_<ps_),NA()," & Replace(f, "{C}", COL_FC_KUM) & "))"
    AddSpillName ws, PFX_V & "C_J_FC", "AI5"
    SetF ws, "AJ5", "LET(" & jzLet & "IF((n_=0)+(p_<ps_),NA()," & Replace(f, "{C}", COL_FC4_KUM) & "))"
    AddSpillName ws, PFX_V & "C_J_FC4", "AJ5"
    SetF ws, "AK5", "LET(" & jzLet & "IF(n_=0,NA()+p_,SUMIFS(" & TC(T_MA_JAHR, COL_ZIEL_PT) & "," & TC(T_MA_JAHR, COL_VERTRAG_ID) & _
         "," & NAME_V_SEL & ")+0*p_))"
    AddSpillName ws, PFX_V & "C_J_ZIEL", "AK5"
    SetF ws, "AL5", "LET(" & jzLet & "IF(n_=0,NA()+p_," & Replace(f, "{C}", COL_SOLL_KUM) & "))"
    AddSpillName ws, PFX_V & "C_J_SOLL", "AL5"
    ws.Range("AG:AL").EntireColumn.Hidden = True

    Ueberschrift ws, "B92", modText.T("DB_V_JAHRESVERLAUF")
    SetF ws, "F92", "LET(z_," & MJS(COL_ZIEL_PT) & ",fc_," & MJS(COL_FC_PT) & ",IF(z_=""""," & _
         Q(modText.T("DB_V_KEIN_JAHRESZIEL")) & "," & Q(modText.T("DB_V_JAHR_KURZ") & " ") & _
         "&TEXT(fc_,""#,##0.0"")&"" / ""&TEXT(z_,""#,##0.0"")&"" PT (""&IF(z_=0,""-"",TEXT(fc_/z_,""0%""))&"")""))"
    ws.Range("F92").Font.Bold = True
    Feld ws, "B93", modText.T("DB_V_MJ_IST"), MJS(COL_IST_PT), "#,##0.0", PFX_V & "K_MJ_IST"
    Feld ws, "E93", modText.T("DB_V_MJ_SOLL"), MJS(COL_SOLL_BIS_PT), "#,##0.0", PFX_V & "K_MJ_SOLL"
    Feld ws, "H93", modText.T("DB_V_MJ_ABW"), MJS(COL_ABW_SOLL_PT), "+#,##0.0;-#,##0.0;0.0", PFX_V & "K_MJ_ABW"
    Feld ws, "K93", modText.T("SP_BEDARF_PT_AT"), MJS(COL_BEDARF_PT_AT), "0.00", PFX_V & "K_MJ_BEDARF"
    Feld ws, "B94", modText.T("LMJ_STICHTAG"), "IF(COUNTIF(" & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & NAME_V_SEL & _
         ")=0,"""",MAXIFS(" & TC(T_MA_JAHR, COL_STICHTAG) & "," & TC(T_MA_JAHR, COL_VERTRAG_ID) & "," & NAME_V_SEL & "))", _
         "dd.mm.yyyy"
    Feld ws, "E94", modText.T("LMJ_FC_4W"), MJS(COL_FC_4W_PT), "#,##0.0", PFX_V & "K_MJ_FC4"
    Feld ws, "H94", modText.T("LMJ_OFFEN"), MJS(COL_OFFEN_PT), "#,##0.0", PFX_V & "K_MJ_OFFEN"
    ' Tabelle je Person (hoechstens 6)
    Kopfzeile ws, ws.Range("B96"), Array("SP_NAME", "SP_ZIEL_PT", "LMJ_IST", "LMJ_SOLL", "LMJ_ABW", "LMJ_FC_JAHR", _
                                         "LMJ_FC_4W", "SP_AMPEL")
    SetF ws, "B97", "LET(m_," & TC(T_MA_JAHR, COL_VERTRAG_ID) & "=" & NAME_V_SEL & ",IF(SUM(--m_)=0," & keine & _
         ",TAKE(SORTBY(FILTER(HSTACK(" & TC(T_MA_JAHR, COL_NAME) & "&""""," & TC(T_MA_JAHR, COL_ZIEL_PT) & "," & _
         TC(T_MA_JAHR, COL_IST_PT) & "," & Blank(TC(T_MA_JAHR, COL_SOLL_BIS_PT)) & "," & Blank(TC(T_MA_JAHR, COL_ABW_SOLL_PT)) & _
         "," & TC(T_MA_JAHR, COL_FC_PT) & "," & TC(T_MA_JAHR, COL_FC_4W_PT) & "," & AmpelF(TC(T_MA_JAHR, COL_AMPEL)) & "),m_)," & _
         "FILTER(" & TC(T_MA_JAHR, COL_NAME) & "&"""",m_),1),6)))", PFX_V & "TAB_MJ"
    ws.Range("C97").Resize(6, 6).NumberFormat = "#,##0.0"
    modListen.AmpelFormat ws.Range("I97").Resize(6, 1)
    Set ch = NewChart(ws, ws.Range("B104:M118"), "chtJahr", modText.T("DB_V_C_JAHR"))
    AddSerie ch, modText.T("DB_V_S_IST"), PFX_V & "C_J_IST", PFX_V & "C_J_MONAT", RGB(31, 78, 121)
    AddSerie ch, modText.T("LMJ_FC_JAHR"), PFX_V & "C_J_FC", PFX_V & "C_J_MONAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("LMJ_FC_4W"), PFX_V & "C_J_FC4", PFX_V & "C_J_MONAT", RGB(237, 125, 49)
    AddSerie ch, modText.T("DB_V_S_JAHRESZIEL"), PFX_V & "C_J_ZIEL", PFX_V & "C_J_MONAT", RGB(192, 0, 0)
    AddSerie ch, modText.T("DB_V_S_SOLL"), PFX_V & "C_J_SOLL", PFX_V & "C_J_MONAT", RGB(112, 173, 71)
    ch.ChartType = xlLine
    LinienStil ch, 2, msoLineDash
    LinienStil ch, 3, msoLineDash
    LinienStil ch, 4, msoLineDash
    LinienStil ch, 5, msoLineRoundDot
    Achse ch, "#,##0"
    ws.Range("B119").Value = modText.T("DB_V_JAHR_HINWEIS")
    ws.Range("B119").Font.Size = 8
    ws.Range("B119").Font.Color = RGB(118, 118, 118)
End Sub

' Korridor: i + (KUM_PT - i) x (Grenze - i) / (FC_PT_ENDE - i), nur an Forecast-Punkten
Private Function Korridor(ByVal anschluss As String, ByVal grenzeCol As String) As String
    Korridor = "LET(i_," & ZahlV(COL_IST_PT) & ",e_," & RohV(COL_FC_PT_ENDE) & ",g_," & RohV(grenzeCol) & _
               ",IF(OR(e_="""",g_=""""),NA(),IF(" & anschluss & ",IF(e_=i_," & FM(COL_KUM_PT) & ",i_+(" & FM(COL_KUM_PT) & _
               "-i_)*(g_-i_)/(e_-i_)),NA())))"
End Function

Private Sub VertragDiagramme(ByVal ws As Worksheet)
    Dim ch As Chart, p As String
    p = PFX_V
    Set ch = NewChart(ws, ws.Range("B19:H35"), "chtBurnup", modText.T("DB_V_C_BURNUP"))
    AddSerie ch, modText.T("DB_V_S_IST"), p & "C_IST", p & "C_MONAT", RGB(31, 78, 121)
    AddSerie ch, modText.T("DB_V_S_FC"), p & "C_FC", p & "C_MONAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("DB_V_S_MIN"), p & "C_MIN", p & "C_MONAT", RGB(180, 199, 231)
    AddSerie ch, modText.T("DB_V_S_MAX"), p & "C_MAX", p & "C_MONAT", RGB(180, 199, 231)
    AddSerie ch, modText.T("SP_BUDGET_PT"), p & "C_BUDGET", p & "C_MONAT", RGB(127, 127, 127)
    AddSerie ch, modText.T("DB_V_MAX_PT"), p & "C_MAXPT", p & "C_MONAT", RGB(192, 0, 0)
    AddSerie ch, modText.T("DB_V_S_SOLL"), p & "C_SOLL", p & "C_MONAT", RGB(112, 173, 71)
    ch.ChartType = xlLine
    LinienStil ch, 2, msoLineDash
    LinienStil ch, 3, msoLineRoundDot
    LinienStil ch, 4, msoLineRoundDot
    LinienStil ch, 6, msoLineDash
    Achse ch, "#,##0"

    Set ch = NewChart(ws, ws.Range("I19:M35"), "chtMonat", modText.T("DB_V_C_MONAT"))
    AddSerie ch, modText.T("DB_V_S_IST_PT"), p & "C_IST_PT", p & "C_MONAT", RGB(31, 78, 121)
    AddSerie ch, modText.T("DB_V_S_FC_PT"), p & "C_FC_PT", p & "C_MONAT", RGB(180, 199, 231)
    ch.ChartType = xlColumnClustered
    On Error Resume Next
    ch.ChartGroups(1).Overlap = 100
    On Error GoTo 0
    Achse ch, "#,##0.0"

    Set ch = NewChart(ws, ws.Range("B37:G50"), "chtPrognose", modText.T("DB_V_C_PROGNOSE"))
    AddSerie ch, modText.T("DB_V_S_FC_ENDE"), p & "C_SNAP_FC", p & "C_SNAP", RGB(68, 114, 196)
    AddSerie ch, modText.T("SP_BUDGET_PT"), p & "C_SNAP_BUDGET", p & "C_SNAP", RGB(127, 127, 127)
    ch.ChartType = xlLineMarkers
    LinienStil ch, 2, msoLineDash
    Achse ch, "#,##0"
End Sub

Private Sub LinienStil(ByVal ch As Chart, ByVal idx As Long, ByVal stil As Long)
    On Error Resume Next
    ch.SeriesCollection(idx).Format.Line.DashStyle = stil
End Sub

Private Sub VertragTabellen(ByVal ws As Worksheet)
    Dim sel As String, keine As String, m As String
    sel = NAME_V_SEL
    keine = Q(modText.T("DB_KEINE"))

    ' Forecast-Details
    Ueberschrift ws, "H37", modText.T("DB_V_FC_DETAILS")
    Feld ws, "H38", modText.T("DB_V_METHODE"), VW(COL_FC_METHODE), , PFX_V & "K_" & COL_FC_METHODE
    Feld ws, "H39", modText.T("DB_V_RATE_3M"), VW(COL_RATE_3M), "0.0000"
    Feld ws, "H40", modText.T("DB_V_RATE_6M"), VW(COL_RATE_6M), "0.0000"
    Feld ws, "H41", modText.T("DB_V_RATE_GES"), VW(COL_RATE_GES), "0.0000"
    Feld ws, "H42", modText.T("DB_V_FC_MIN"), VW(COL_FC_PT_MIN), "#,##0.0"
    Feld ws, "H43", modText.T("DB_V_FC_MAX"), VW(COL_FC_PT_MAX), "#,##0.0"
    Feld ws, "H44", modText.T("DB_V_OVERRIDE"), JaNein(VW(COL_OVERRIDE_AKTIV))
    ws.Range("H46").Value = modText.T("DB_V_ANPASSUNGEN")
    ws.Range("H46").Font.Bold = True
    Kopfzeile ws, ws.Range("H47"), Array("DB_V_SP_ART", "DB_V_SP_WERT", "DB_V_SP_GUELTIG_BIS", "DB_V_SP_BEGRUENDUNG")
    m = TC(T_FORECASTOVERRIDE, COL_VERTRAG_ID) & "=" & sel
    SetF ws, "H48", "LET(m_," & m & ",IF(SUM(--m_)=0," & keine & ",FILTER(HSTACK(" & _
         TC(T_FORECASTOVERRIDE, COL_ART) & "&""""," & Blank(TC(T_FORECASTOVERRIDE, COL_WERT)) & "," & _
         Blank(TC(T_FORECASTOVERRIDE, COL_GUELTIG_BIS)) & "," & TC(T_FORECASTOVERRIDE, COL_BEGRUENDUNG) & "&""""),m_)))"
    ws.Range("J48").Resize(5, 1).NumberFormat = "dd.mm.yyyy"

    ' Ampel-Detail
    Ueberschrift ws, "B52", modText.T("DB_V_AMPEL_DETAIL")
    Kopfzeile ws, ws.Range("B53"), Array("DB_V_SP_INDIKATOR", "SP_AMPEL", "DB_V_SP_MESSWERT", "DB_V_SP_GELB", "DB_V_SP_ROT", _
                                         "DB_V_SP_TEXT")
    m = TC(T_AMPEL_DETAIL, COL_VERTRAG_ID) & "=" & sel
    SetF ws, "B54", "LET(m_," & m & ",IF(SUM(--m_)=0," & keine & ",FILTER(HSTACK(" & TC(T_AMPEL_DETAIL, COL_INDIKATOR) & _
         "&""""," & AmpelF(TC(T_AMPEL_DETAIL, COL_ERGEBNIS)) & "," & Blank(TC(T_AMPEL_DETAIL, COL_MESSWERT)) & "," & _
         Blank(TC(T_AMPEL_DETAIL, COL_GELB_AB)) & "," & Blank(TC(T_AMPEL_DETAIL, COL_ROT_AB)) & "," & _
         TC(T_AMPEL_DETAIL, COL_TEXT) & "&""""),m_)))", PFX_V & "TAB_AMPEL"
    ws.Range("D54").Resize(16, 3).NumberFormat = "#,##0.00"
    modListen.AmpelFormat ws.Range("C54").Resize(16, 1)

    ' Konditionen und Massnahmen
    Ueberschrift ws, "B69", modText.T("DB_V_KONDITIONEN")
    Kopfzeile ws, ws.Range("B70"), Array("DB_V_SP_AB", "DB_V_SP_BIS", "DB_V_SP_TAGESSATZ")
    m = TC(T_KONDITION, COL_VERTRAG_ID) & "=" & sel
    ' neueste 6 Tagessaetze (Platz bis zur naechsten Ueberschrift)
    SetF ws, "B71", "LET(m_," & m & ",IF(SUM(--m_)=0," & keine & ",TAKE(SORTBY(FILTER(HSTACK(" & _
         TC(T_KONDITION, COL_GUELTIG_AB) & "," & Blank(TC(T_KONDITION, COL_GUELTIG_BIS)) & "," & _
         TC(T_KONDITION, COL_TAGESSATZ) & "),m_),FILTER(" & TC(T_KONDITION, COL_GUELTIG_AB) & ",m_),-1),6)))", _
         PFX_V & "TAB_KOND"
    ws.Range("B71").Resize(6, 2).NumberFormat = "dd.mm.yyyy"
    ws.Range("D71").Resize(6, 1).NumberFormat = "#,##0.00"
    Ueberschrift ws, "F69", modText.T("DB_V_MASSNAHMEN")
    Kopfzeile ws, ws.Range("F70"), Array("DB_V_SP_TITEL", "DB_V_VERANTWORTLICH", "DB_V_SP_FAELLIG", "SP_STATUS")
    m = TC(T_MASSNAHME, COL_VERTRAG_ID) & "=" & sel
    ' hoechstens 6 Massnahmen, naechste Faelligkeit zuerst
    SetF ws, "F71", "LET(m_," & m & ",IF(SUM(--m_)=0," & keine & ",TAKE(SORTBY(FILTER(HSTACK(" & TC(T_MASSNAHME, COL_TITEL) & _
         "&""""," & TC(T_MASSNAHME, COL_VERANTWORTLICH) & "&""""," & Blank(TC(T_MASSNAHME, COL_FAELLIG)) & "," & _
         TC(T_MASSNAHME, COL_STATUS) & "&""""),m_),FILTER(" & TC(T_MASSNAHME, COL_FAELLIG) & ",m_),1),6)))"
    ws.Range("H71").Resize(6, 1).NumberFormat = "dd.mm.yyyy"

    ' Aenderungshistorie (letzte 10)
    Ueberschrift ws, "B78", modText.T("DB_V_HISTORIE")
    Kopfzeile ws, ws.Range("B79"), Array("SP_ZEITPUNKT", "SP_BENUTZER", "DB_V_SP_FELD", "DB_V_SP_ALT", "DB_V_SP_NEU")
    m = "(" & TC(T_AENDERUNG, COL_TABELLE) & "=" & Q(T_VERTRAG) & ")*(" & TC(T_AENDERUNG, COL_SCHLUESSEL) & "=" & sel & ")"
    SetF ws, "B80", "LET(m_," & m & ",IF(SUM(m_)=0," & keine & ",TAKE(SORTBY(FILTER(HSTACK(" & _
         TC(T_AENDERUNG, COL_ZEITPUNKT) & "," & TC(T_AENDERUNG, COL_BENUTZER) & "&""""," & TC(T_AENDERUNG, COL_FELD) & _
         "&""""," & TC(T_AENDERUNG, COL_WERT_ALT) & "&""""," & TC(T_AENDERUNG, COL_WERT_NEU) & "&""""),m_),FILTER(" & _
         TC(T_AENDERUNG, COL_ZEITPUNKT) & ",m_),-1),10)))"
    ws.Range("B80").Resize(10, 1).NumberFormat = "dd.mm.yyyy hh:mm"

    ' Jahresziele je Kalenderjahr (hoechstens 8 Jahre)
    Ueberschrift ws, "H78", modText.T("DB_V_JAHRESZIELE")
    Kopfzeile ws, ws.Range("H79"), Array("SP_JAHR", "SP_IST_PT", "DB_V_SP_FC_JAHR", "SP_STATUS")
    m = TC(T_JAHR_KENNZAHL, COL_VERTRAG_ID) & "=" & sel
    SetF ws, "H80", "LET(m_," & m & ",IF(SUM(--m_)=0," & keine & ",TAKE(SORTBY(FILTER(HSTACK(" & _
         TC(T_JAHR_KENNZAHL, COL_JAHR) & "," & _
         TC(T_JAHR_KENNZAHL, COL_IST_PT) & "," & TC(T_JAHR_KENNZAHL, COL_FC_PT) & "," & _
         TC(T_JAHR_KENNZAHL, COL_STATUS) & "&""""),m_),FILTER(" & _
         TC(T_JAHR_KENNZAHL, COL_JAHR) & ",m_),1),8)))", PFX_V & "TAB_JAHR"
    ws.Range("H80").Resize(8, 1).NumberFormat = "0"
    ws.Range("I80").Resize(8, 2).NumberFormat = "#,##0.0"
End Sub

'------------------------------------------------------------------------------
' Projekt-Dashboard
'------------------------------------------------------------------------------

Public Sub BuildProjekt()
    Dim ws As Worksheet, alt As String
    Set ws = ThisWorkbook.Worksheets(SHEET_DB_PROJEKT)
    alt = Auswahl(NAME_P_SEL)
    mSchritt = "Blattschutz": modApp.UnprotectSheet ws
    mSchritt = "Leeren": ClearSheet ws, PFX_P
    mSchritt = "Layout": LayoutBasics ws
    mSchritt = "Kopf": ProjektKopf ws, alt
    mSchritt = "Hilfsbereiche": ProjektHelpers ws
    mSchritt = "Diagramme": ProjektDiagramme ws
    mSchritt = "Vertragsliste": ProjektVertraege ws
    mSchritt = "Druck": Druck ws, 332, modText.T("DB_P_TITEL"), 30
    mSchritt = "Schutz": Schutz ws
    mSchritt = ""
End Sub

Private Function PW(ByVal col As String) As String
    PW = WertF(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID, col, NAME_P_SEL)
End Function

Private Sub ProjektKopf(ByVal ws As Worksheet, ByVal alt As String)
    Dim n As String
    n = PFX_P & "K_"
    Titel ws, modText.T("DB_P_TITEL")
    AuswahlZelle ws, modText.T("DB_P_AUSWAHL"), NAME_P_SEL, "IFERROR(SORT(FILTER(" & TC(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID) & _
                 "," & TC(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID) & "<>"""")),"""")", PFX_P, alt
    SetF ws, "D3", PW(COL_PROJEKTNAME)
    ws.Range("D3").Font.Bold = True
    ws.Range("D3").Font.Size = 12
    ws.Range("H3").Value = modText.T("DB_DATENSTAND")
    ws.Range("H3").HorizontalAlignment = xlRight
    SetF ws, "I3", PW(COL_DATENSTAND), , "dd.mm.yyyy"
    SetF ws, "K3", AmpelF(PW(COL_AMPEL))
    ws.Range("K3").Font.Bold = True
    modListen.AmpelFormat ws.Range("K3")
    SetF ws, "AE5", PW(COL_AMPEL), PFX_P & "K_AMPEL"
    Feld ws, "B5", modText.T("SP_VERANTWORTLICH"), PW(COL_VERANTWORTLICHER)
    Feld ws, "B6", modText.T("SP_AMPEL_GRUND"), PW(COL_AMPEL_GRUND)
    ws.Range("C6").Font.Bold = False

    Kachel2 ws, "B8:C11", modText.T("DB_P_K_BUDGET"), PW(COL_BUDGET_EUR), "#,##0", n & COL_BUDGET_EUR, _
            "LET(pb_," & PW(COL_BUDGET_EUR) & ",IF(OR(pb_="""",pb_=0),""""," & PW(COL_SUMME_VERTRAGSBUDGET_EUR) & "/pb_))", _
            "0.0%", n & "ABDECKUNG", modText.T("DB_P_ABDECKUNG")
    Kachel2 ws, "D8:E11", modText.T("DB_P_K_VERTRAGSBUDGET"), PW(COL_SUMME_VERTRAGSBUDGET_EUR), "#,##0", _
            n & COL_SUMME_VERTRAGSBUDGET_EUR, PW(COL_ANZ_VERTRAEGE), "0", n & COL_ANZ_VERTRAEGE, modText.T("DB_P_VERTRAEGE")
    Kachel2 ws, "F8:G11", modText.T("DB_V_IST_EUR"), PW(COL_IST_EUR), "#,##0", n & COL_IST_EUR
    Kachel2 ws, "H8:I11", modText.T("SP_FC_EUR"), PW(COL_FC_EUR), "#,##0", n & COL_FC_EUR, _
            PW(COL_MEHRKOSTEN_EUR), "#,##0", n & COL_MEHRKOSTEN_EUR, modText.T("SP_MEHRKOSTEN")
    Kachel2 ws, "J8:K11", modText.T("DB_K_KRITISCH"), PW(COL_ANZ_ROT), "0", "", _
            PW(COL_ANZ_GELB), "0", "", modListen.AmpelText("GELB"), PW(COL_ANZ_GRAU), "0", "", modListen.AmpelText("GRAU")
    ws.Range("J9").Font.Color = RGB(192, 0, 0)
    ws.Range("K9").Value = modListen.AmpelText("ROT")
    ws.Range("K9").Font.Size = 9
    Kachel2 ws, "L8:M11", modText.T("SP_EXPOSURE"), PW(COL_EXPOSURE_EUR), "#,##0", ""
End Sub

Private Sub ProjektHelpers(ByVal ws As Worksheet)
    Dim b As String, fc As String, ist As String, mask As String, per As String, pd As String
    ws.Range("P4").Resize(1, 5).Value = Array("Projekt", "Ist", "FC-Rest", "Rest", "Ueberschreitung")
    SetF ws, "P5", "IF(" & NAME_P_SEL & "=""""," & Q("-") & "," & NAME_P_SEL & ")"
    AddName PFX_P & "C_LABEL", "=" & ws.Name & "!$P$5"
    ist = "N(" & PW(COL_IST_EUR) & ")"
    fc = "N(" & PW(COL_FC_EUR) & ")"
    b = "LET(pb_," & PW(COL_BUDGET_EUR) & ",IF(pb_=""""," & PW(COL_SUMME_VERTRAGSBUDGET_EUR) & ",pb_))"
    SetF ws, "Q5", "IFERROR(" & ist & ",0)", PFX_P & "C_IST"
    SetF ws, "R5", "IFERROR(" & fc & "-" & ist & ",0)", PFX_P & "K_FCREST"
    SetF ws, "S5", "IFERROR(MAX(0,N(" & b & ")-" & fc & "),0)", PFX_P & "K_REST"
    SetF ws, "T5", "IFERROR(MAX(0," & fc & "-N(" & b & ")),0)", PFX_P & "K_UEBER"

    ' Verlauf: Monate der Projektvertraege, kumuliert
    ws.Range("V4").Resize(1, 4).Value = Array("Monat", "Ist kum", "FC kum", "Vertragsbudget")
    ws.Range("V5").Resize(400, 1).NumberFormat = "dd.mm.yyyy"
    mask = "XLOOKUP(" & FM(COL_VERTRAG_ID) & "," & K(COL_VERTRAG_ID) & "," & K(COL_PROJEKT_ID) & ","""")=" & NAME_P_SEL
    per = "LET(m_," & mask & ",p_,SORT(UNIQUE(FILTER(" & FM(COL_PERIODE) & ",m_))),"
    pd = "d_,MAX(" & K(COL_DATENSTAND) & "),pd_,YEAR(d_)*100+MONTH(d_),"
    SetF ws, "V5", per & "IFERROR(DATE(INT(p_/100),MOD(p_,100)+1,0),NA()))"
    AddSpillName ws, PFX_P & "C_MONAT", "V5"
    SetF ws, "W5", per & pd & "s_,MAP(p_,LAMBDA(q_,SUM(m_*(" & FM(COL_PERIODE) & "=q_)*(" & FM(COL_TYP) & "=""IST"")*" & _
                   FM(COL_EUR) & "))),c_,SCAN(0,s_,LAMBDA(a_,b_,a_+b_)),IFERROR(IF(p_<=pd_,c_,NA()),NA()))"
    AddSpillName ws, PFX_P & "C_IST_KUM", "W5"
    SetF ws, "X5", per & pd & "s_,MAP(p_,LAMBDA(q_,SUM(m_*(" & FM(COL_PERIODE) & "=q_)*" & FM(COL_EUR) & "))),c_," & _
                   "SCAN(0,s_,LAMBDA(a_,b_,a_+b_)),IFERROR(IF(p_>=pd_,c_,NA()),NA()))"
    AddSpillName ws, PFX_P & "C_FC_KUM", "X5"
    SetF ws, "Y5", per & "IFERROR(p_*0+N(" & PW(COL_SUMME_VERTRAGSBUDGET_EUR) & "),NA()))"
    AddSpillName ws, PFX_P & "C_BUDGET", "Y5"
    ws.Range("P:AE").EntireColumn.Hidden = True
End Sub

Private Sub ProjektDiagramme(ByVal ws As Worksheet)
    Dim ch As Chart, p As String
    p = PFX_P
    Set ch = NewChart(ws, ws.Range("B13:F28"), "chtBudget", modText.T("DB_P_C_BUDGET"))
    AddSerie ch, modText.T("DB_V_IST_EUR"), p & "C_IST", p & "C_LABEL", RGB(31, 78, 121)
    AddSerie ch, modText.T("DB_P_S_FCREST"), p & "K_FCREST", p & "C_LABEL", RGB(155, 194, 230)
    AddSerie ch, modText.T("DB_P_S_REST"), p & "K_REST", p & "C_LABEL", RGB(217, 217, 217)
    AddSerie ch, modText.T("DB_P_S_UEBER"), p & "K_UEBER", p & "C_LABEL", RGB(192, 0, 0)
    ch.ChartType = xlBarStacked
    Achse ch, "#,##0"

    Set ch = NewChart(ws, ws.Range("G13:M28"), "chtVerlauf", modText.T("DB_P_C_VERLAUF"))
    AddSerie ch, modText.T("DB_V_S_IST"), p & "C_IST_KUM", p & "C_MONAT", RGB(31, 78, 121)
    AddSerie ch, modText.T("DB_V_S_FC"), p & "C_FC_KUM", p & "C_MONAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("DB_P_K_VERTRAGSBUDGET"), p & "C_BUDGET", p & "C_MONAT", RGB(127, 127, 127)
    ch.ChartType = xlLine
    LinienStil ch, 2, msoLineDash
    Achse ch, "#,##0"
End Sub

Private Sub ProjektVertraege(ByVal ws As Worksheet)
    Dim x As String
    Ueberschrift ws, "B30", modText.T("DB_P_VERTRAGSLISTE")
    Kopfzeile ws, ws.Range("B31"), Array("SP_AMPEL", "SP_ID", "SP_BEZEICHNUNG", "SP_MITARBEITER", "SP_ENDE", _
                                         "SP_ENTSCHEIDUNG_BIS", "DB_P_SP_VERBRAUCH", "DB_SP_FC_BUDGET", "SP_EXPOSURE", "SP_AMPEL_GRUND")
    x = "HSTACK(" & AmpelF(K(COL_AMPEL)) & "," & K(COL_VERTRAG_ID) & "," & K(COL_BEZEICHNUNG) & "&""""," & _
        K(COL_MA_NAMEN) & "&""""," & Blank(K(COL_ENDE)) & "," & Blank(K(COL_ENTSCHEIDUNG_BIS)) & "," & _
        Blank(K(COL_VERBRAUCH_EUR_PCT)) & ",IF(" & K(COL_FC_EUR_ENDE) & "="""",""""," & "IFERROR(" & K(COL_FC_EUR_ENDE) & _
        "/" & K(COL_BUDGET_EUR) & ",""""))," & Blank(K(COL_EXPOSURE_EUR)) & "," & K(COL_AMPEL_GRUND) & "&"""")"
    SetF ws, "B32", TopFormel("1", x, K(COL_RISIKO_SCORE), 0, "(" & NAME_P_SEL & "<>"""")*(" & K(COL_PROJEKT_ID) & "=" & NAME_P_SEL & ")"), _
         PFX_P & "TAB_VERTRAG"
    ws.Range("F32").Resize(300, 2).NumberFormat = "dd.mm.yyyy"
    ws.Range("H32").Resize(300, 2).NumberFormat = "0.0%"
    ws.Range("J32").Resize(300, 1).NumberFormat = "#,##0"
    modListen.AmpelFormat ws.Range("B32").Resize(300, 1)
End Sub

'==============================================================================
' Phase 8c: Mitarbeiter-Dashboard (Kap. 16.5)
' Auswahl "Name (MA_ID)" oder nur MA_ID (Drilldown). Datenschutzschalter INTERN_PERSONENBEZUG = FALSCH:
' interne Mitarbeiter erscheinen nicht in der Auswahl, und eine eingetippte interne ID zeigt keine Daten.
'==============================================================================

Public Sub BuildMitarbeiter()
    Dim ws As Worksheet, alt As String
    Set ws = ThisWorkbook.Worksheets(SHEET_DB_MITARBEITER)
    alt = Auswahl(NAME_A_SEL)
    mSchritt = "Blattschutz": modApp.UnprotectSheet ws
    mSchritt = "Leeren": ClearSheet ws, PFX_A
    mSchritt = "Layout": LayoutBasics ws
    mSchritt = "Kopf": MaKopf ws, alt
    mSchritt = "Kacheln": MaKacheln ws
    mSchritt = "Hilfsbereiche": MaHelpers ws
    mSchritt = "Diagramme": MaDiagramme ws
    mSchritt = "Vertraege": MaVertraege ws
    mSchritt = "Druck": Druck ws, 66, modText.T("DB_A_TITEL"), 0
    mSchritt = "Schutz": Schutz ws
    mSchritt = ""
End Sub

Private Function MaId() As String
    MaId = PFX_A & "ID"
End Function

' Datenschutzschalter aus tbl_Config (WAHR/TRUE/leer = personenbezogen erlaubt)
Private Function InternAus() As String
    InternAus = "LET(x_,XLOOKUP(""INTERN_PERSONENBEZUG""," & TC(T_CONFIG, COL_SCHLUESSEL) & "," & TC(T_CONFIG, COL_WERT) & _
                ",TRUE),OR(x_=FALSE,UPPER(x_&"""")=""FALSE"",UPPER(x_&"""")=""FALSCH"",UPPER(x_&"""")=""NEIN"",x_&""""=""0""))"
End Function

Private Function AW(ByVal col As String) As String
    AW = WertF(T_MA_KENNZAHL, COL_MA_ID, col, MaId())
End Function

' Summe einer Spalte von tbl_MA_Jahr ueber die Vertraege der Person ("" ohne Jahresziel)
Private Function MJ(ByVal col As String) As String
    MJ = "IF(COUNTIF(" & TC(T_MA_JAHR, COL_MA_ID) & "," & MaId() & ")=0,"""",SUMIFS(" & TC(T_MA_JAHR, col) & "," & _
         TC(T_MA_JAHR, COL_MA_ID) & "," & MaId() & "))"
End Function

' schlechteste Jahresziel-Ampel der Person
Private Function MJAmpel() As String
    MJAmpel = "LET(a_,IFERROR(FILTER(" & TC(T_MA_JAHR, COL_AMPEL) & "," & TC(T_MA_JAHR, COL_MA_ID) & "=" & MaId() & "),"""")," & _
              "IF(OR(a_=""ROT""),""ROT"",IF(OR(a_=""GELB""),""GELB"",IF(OR(a_=""GRUEN""),""GRUEN"",IF(OR(a_=""NA""),""NA"","""")))))"
End Function

Private Function MW(ByVal col As String) As String
    MW = WertF(T_MITARBEITER, COL_MA_ID, col, MaId())
End Function

Private Function ZU(ByVal col As String) As String
    ZU = TC(T_ZUORDNUNG, col)
End Function

Private Sub MaKopf(ByVal ws As Worksheet, ByVal alt As String)
    Dim n As String
    n = PFX_A & "K_"
    Titel ws, modText.T("DB_A_TITEL")
    AuswahlZelle ws, modText.T("DB_A_AUSWAHL"), NAME_A_SEL, "LET(aus_," & InternAus() & ",n_," & _
                 TC(T_MA_KENNZAHL, COL_NAME) & "&"" (""&" & TC(T_MA_KENNZAHL, COL_MA_ID) & "&"")"",m_,(" & _
                 TC(T_MA_KENNZAHL, COL_MA_ID) & "<>"""")*IF(aus_,--(" & TC(T_MA_KENNZAHL, COL_MA_ART) & "<>""INTERN""),1)," & _
                 "IFERROR(SORT(FILTER(n_,m_)),""""))", PFX_A, alt
    ws.Range("C3").NumberFormat = "@"
    ' ID aus "Name (ID)" bzw. direkt eingetragene ID; interne bei ausgeschaltetem Personenbezug -> ""
    SetF ws, "AE6", "LET(s_," & NAME_A_SEL & "&"""",i_,IFERROR(TEXTBEFORE(TEXTAFTER(s_,""("",-1),"")""),s_),aus_," & _
         InternAus() & ",art_,XLOOKUP(i_," & TC(T_MITARBEITER, COL_MA_ID) & "," & TC(T_MITARBEITER, COL_MA_ART) & _
         ","""")&"""",IF(AND(aus_,art_=""INTERN""),"""",i_))", MaId()
    SetF ws, "F3", AW(COL_NAME)
    ws.Range("F3").Font.Bold = True
    ws.Range("F3").Font.Size = 12
    ws.Range("I3").Value = modText.T("DB_DATENSTAND")
    ws.Range("I3").HorizontalAlignment = xlRight
    SetF ws, "J3", AW(COL_DATENSTAND), , "dd.mm.yyyy"
    SetF ws, "L3", AmpelF(AW(COL_AMPEL))
    ws.Range("L3").Font.Bold = True
    modListen.AmpelFormat ws.Range("L3")
    SetF ws, "AE5", AW(COL_AMPEL), n & "AMPEL"

    Feld ws, "B5", modText.T("SP_ART"), MW(COL_MA_ART), , n & COL_MA_ART
    Feld ws, "B6", modText.T("SP_OE"), MW(COL_OE)
    Feld ws, "B7", modText.T("SP_KST"), MW(COL_KOSTENSTELLE)
    Feld ws, "E5", modText.T("SP_LIEFERANT"), MW(COL_LIEFERANT_ID)
    Feld ws, "E6", modText.T("SP_EINTRITT"), MW(COL_EINTRITT), "dd.mm.yyyy"
    Feld ws, "E7", modText.T("SP_AUSTRITT"), MW(COL_AUSTRITT), "dd.mm.yyyy"
    Feld ws, "H5", modText.T("SP_PERNR"), MW(COL_PERNR)
    Feld ws, "H6", modText.T("SP_STATUS"), MW(COL_STATUS)
    Feld ws, "H7", modText.T("SP_CATS"), JaNein(MW(COL_CATS_RELEVANT))
    Feld ws, "B9", modText.T("SP_AMPEL_GRUND"), AW(COL_AMPEL_GRUND)
    ws.Range("C9").Font.Bold = False
    SetF ws, "AE7", AW(COL_NAME), n & COL_NAME
    ' Jahresziel der Person zum letzten Buchungstag (tbl_MA_Jahr, Kap. 13.12b)
    Feld ws, "B10", modText.T("DB_A_MJ_ZIEL"), MJ(COL_ZIEL_PT), "#,##0.0", n & "MJ_ZIEL"
    Feld ws, "E10", modText.T("DB_A_MJ_IST"), MJ(COL_IST_PT), "#,##0.0", n & "MJ_IST"
    Feld ws, "H10", modText.T("DB_A_MJ_FC"), MJ(COL_FC_PT), "#,##0.0", n & "MJ_FC"
    Feld ws, "K10", modText.T("SP_FC_QUOTE_ZIEL"), "LET(z_," & MJ(COL_ZIEL_PT) & ",f_," & MJ(COL_FC_PT) & _
         ",IF(OR(z_="""",z_=0),"""",f_/z_))", "0%", n & "MJ_QUOTE"
    SetF ws, "M10", AmpelF(MJAmpel())
    modListen.AmpelFormat ws.Range("M10")
End Sub

Private Sub MaKacheln(ByVal ws As Worksheet)
    Dim n As String, vids As String
    n = PFX_A & "K_"
    Kachel2 ws, "B11:C14", modText.T("DB_A_K_VERTRAEGE"), AW(COL_ANZ_VERTRAEGE_AKTIV), "0", n & COL_ANZ_VERTRAEGE_AKTIV, _
            AW(COL_ANZ_KRITISCH), "0", "", modListen.AmpelText("ROT")
    Kachel2 ws, "D11:E14", modText.T("SP_IST_PT"), AW(COL_IST_PT), "#,##0.0", n & COL_IST_PT, _
            AW(COL_IST_EUR), "#,##0", "", modText.T("DB_V_IST_EUR")
    Kachel2 ws, "F11:G14", modText.T("SP_FC_PT"), AW(COL_FC_PT), "#,##0.0", n & COL_FC_PT, _
            AW(COL_FC_EUR), "#,##0", "", modText.T("SP_FC_EUR")
    Kachel2 ws, "H11:I14", modText.T("DB_A_K_AUSLASTUNG"), AW(COL_AUSLASTUNG_PCT), "0.0%", n & COL_AUSLASTUNG_PCT
    ws.Range("H14").Value = modText.T("DB_A_AUSLASTUNG_HINWEIS")
    ' kumulierte Einsatzdauer (Arbeitnehmerueberlassung): groesster Messwert der zugeordneten Vertraege
    vids = "FILTER(" & ZU(COL_VERTRAG_ID) & ",(" & ZU(COL_MA_ID) & "=" & MaId() & ")*(" & ZU(COL_AKTIV) & "<>FALSE))"
    Kachel2 ws, "J11:K14", modText.T("DB_A_K_EINSATZ"), "IFERROR(MAX(FILTER(" & TC(T_AMPEL_DETAIL, COL_MESSWERT) & ",(" & _
            TC(T_AMPEL_DETAIL, COL_INDIKATOR) & "=""EINSATZDAUER"")*ISNUMBER(XMATCH(" & TC(T_AMPEL_DETAIL, COL_VERTRAG_ID) & _
            "," & vids & "))*(" & TC(T_AMPEL_DETAIL, COL_MESSWERT) & "<>""""))),"""")", "0.0", n & "EINSATZDAUER"
    ws.Range("J14").Value = modText.T("DB_A_EINSATZ_HINWEIS")
    Kachel2 ws, "L11:M14", modText.T("DB_A_K_STUNDEN"), "IFERROR(INDEX(" & PFX_A & "C_IST,ROWS(" & PFX_A & "C_IST)),"""")", _
            "#,##0.0", "", "IFERROR(INDEX(" & PFX_A & "C_SOLL,ROWS(" & PFX_A & "C_SOLL)),"""")", "#,##0.0", "", _
            modText.T("DB_A_SOLL_STD")
End Sub

Private Sub MaHelpers(ByVal ws As Worksheet)
    Dim f As String
    ws.Range("P4").Resize(1, 3).Value = Array("Monat", "Ist Std", "Soll Std")
    ws.Range("P5").Resize(20, 1).NumberFormat = "dd.mm.yyyy"
    f = "LET(f_," & TC(T_MA_MONAT, COL_MA_ID) & "=" & MaId() & ",IFERROR(SORTBY(FILTER("
    SetF ws, "P5", f & "DATE(INT(" & TC(T_MA_MONAT, COL_PERIODE) & "/100),MOD(" & TC(T_MA_MONAT, COL_PERIODE) & _
         ",100)+1,0),f_),FILTER(" & TC(T_MA_MONAT, COL_PERIODE) & ",f_),1),NA()))"
    AddSpillName ws, PFX_A & "C_MONAT", "P5"
    SetF ws, "Q5", f & TC(T_MA_MONAT, COL_IST_STD) & ",f_),FILTER(" & TC(T_MA_MONAT, COL_PERIODE) & ",f_),1),NA()))"
    AddSpillName ws, PFX_A & "C_IST", "Q5"
    SetF ws, "R5", f & TC(T_MA_MONAT, COL_SOLL_STD) & ",f_),FILTER(" & TC(T_MA_MONAT, COL_PERIODE) & ",f_),1),NA()))"
    AddSpillName ws, PFX_A & "C_SOLL", "R5"
    ws.Range("P:AE").EntireColumn.Hidden = True
End Sub

Private Sub MaDiagramme(ByVal ws As Worksheet)
    Dim ch As Chart, p As String
    p = PFX_A
    Set ch = NewChart(ws, ws.Range("B16:M30"), "chtAuslastung", modText.T("DB_A_C_AUSLASTUNG"))
    AddSerie ch, modText.T("DB_A_S_IST"), p & "C_IST", p & "C_MONAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("DB_A_S_SOLL"), p & "C_SOLL", p & "C_MONAT", RGB(237, 125, 49)
    ch.ChartType = xlColumnClustered
    On Error Resume Next
    ch.SeriesCollection(2).ChartType = xlLineMarkers
    ch.Axes(xlCategory).TickLabels.NumberFormat = "mmm yy"
    On Error GoTo 0
    Achse ch, "#,##0"
End Sub

' Zuordnungen (neueste zuerst, hoechstens 12) und Zeitleiste ueber 11 Monate um den Datenstand
Private Sub MaVertraege(ByVal ws As Worksheet)
    Dim m As String, ab As String, bis As String, sortiert As String, keine As String, d As String
    keine = Q(modText.T("DB_KEINE"))
    m = "(" & ZU(COL_MA_ID) & "=" & MaId() & ")*(" & ZU(COL_AKTIV) & "<>FALSE)*(" & MaId() & "<>"""")"
    ' Zeitraum der Zuordnung, sonst Laufzeit des Vertrags; leere Vertragsdaten liefert XLOOKUP als 0 -> ""
    ab = "IF(" & ZU(COL_GUELTIG_AB) & "="""",LET(w_,XLOOKUP(" & ZU(COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & _
         "," & TC(T_VERTRAG, COL_START) & ",""""),IF(w_=0,"""",w_)),"  & ZU(COL_GUELTIG_AB) & ")"
    bis = "IF(" & ZU(COL_GUELTIG_BIS) & "="""",LET(w_,XLOOKUP(" & ZU(COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & _
          "," & TC(T_VERTRAG, COL_ENDE) & ",""""),IF(w_=0,"""",w_)),"  & ZU(COL_GUELTIG_BIS) & ")"
    ' Sortierung: Beginn absteigend, dann Vertrag (leerer Beginn = ganz alt)
    sortiert = "TAKE(SORTBY(FILTER(x_,m_),FILTER(IF(" & ab & "="""",0," & ab & "),m_),-1,FILTER(" & ZU(COL_VERTRAG_ID) & _
               ",m_),1),12)"

    Ueberschrift ws, "B32", modText.T("DB_A_VERTRAEGE")
    Kopfzeile ws, ws.Range("B33"), Array("SP_ID", "SP_BEZEICHNUNG", "DB_V_SP_AB", "DB_V_SP_BIS", "DB_A_SP_AUSLASTUNG", _
                                         "SP_AMPEL", "SP_BUDGET_EUR", "DB_V_IST_EUR", "SP_FC_EUR")
    SetF ws, "B34", "LET(m_," & m & ",x_,HSTACK(" & ZU(COL_VERTRAG_ID) & ",MAP(" & ZU(COL_VERTRAG_ID) & _
         ",LAMBDA(v_,XLOOKUP(v_," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_BEZEICHNUNG) & ","""")&""""))," & _
         ab & "," & bis & "," & Blank(ZU(COL_AUSLASTUNG_PCT)) & "," & AmpelF("MAP(" & ZU(COL_VERTRAG_ID) & _
         ",LAMBDA(v_,XLOOKUP(v_," & K(COL_VERTRAG_ID) & "," & K(COL_AMPEL) & ","""")&""""))") & "," & _
         KzSpalte(COL_BUDGET_EUR) & "," & KzSpalte(COL_IST_EUR) & "," & KzSpalte(COL_FC_EUR_ENDE) & ")," & _
         "IF(SUM(m_)=0," & keine & "," & sortiert & "))", PFX_A & "TAB_VERTRAG"
    ws.Range("D34").Resize(12, 2).NumberFormat = "dd.mm.yyyy"
    ws.Range("F34").Resize(12, 1).NumberFormat = "0%"
    ws.Range("H34").Resize(12, 3).NumberFormat = "#,##0"
    modListen.AmpelFormat ws.Range("G34").Resize(12, 1)

    ' Zeitleiste: Vertrag + 11 Monate (1 = Zuordnung beruehrt den Monat)
    Ueberschrift ws, "B48", modText.T("DB_A_ZEITLEISTE")
    d = "MAX(" & K(COL_DATENSTAND) & ")"
    SetF ws, "C49", "IFERROR(EDATE(DATE(YEAR(" & d & "),MONTH(" & d & "),1),SEQUENCE(1,11,-5)),"""")", , "mmm yy"
    ws.Range("C49:M49").NumberFormat = "mmm yy"
    ws.Range("C49:M49").Font.Bold = True
    ws.Range("C49:M49").HorizontalAlignment = xlCenter
    SetF ws, "B50", "LET(m_," & m & ",a_,IF(" & ab & "="""",DATE(1900,1,1)," & ab & "),b_,IF(" & bis & _
         "="""",DATE(9999,12,31)," & bis & "),ms_,EDATE(DATE(YEAR(" & d & "),MONTH(" & d & "),1),SEQUENCE(1,11,-5))," & _
         "me_,EOMONTH(ms_,0),x_,HSTACK(" & ZU(COL_VERTRAG_ID) & ",IF((a_<=me_)*(b_>=ms_),1,""""))," & _
         "IF(SUM(m_)=0," & keine & "," & sortiert & "))", PFX_A & "TAB_GANTT"
    With ws.Range("C50:M61").FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=1")
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = RGB(68, 114, 196)
    End With
    ws.Range("C50:M61").HorizontalAlignment = xlCenter
End Sub

' Spalte aus tbl_Kennzahl je Zuordnung (leer bleibt leer)
Private Function KzSpalte(ByVal col As String) As String
    KzSpalte = "MAP(" & ZU(COL_VERTRAG_ID) & ",LAMBDA(v_,LET(x_,XLOOKUP(v_," & K(COL_VERTRAG_ID) & "," & K(col) & _
               ",""""),IF(x_="""","""",x_))))"
End Function
