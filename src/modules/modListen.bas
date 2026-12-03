Attribute VB_Name = "modListen"
'==============================================================================
' modListen - Listenblaetter L_* (docs Kap. 6.3, Variante B)
'
' VBA schreibt die Listen als Excel-Tabelle mit Werten (keine Formeln). Damit
' funktionieren Filtern, Sortieren und Kopieren - auch spaeter in Excel im Browser.
' Die Listen sind Ansichten: Sie werden nach jedem Speichern und bei jedem Build
' neu geschrieben; Aenderungen darin gehen verloren. Doppelklick oeffnet die Maske
' (modNavigation). Listenblaetter werden nicht geschuetzt, damit Sortieren und
' Filtern uneingeschraenkt funktionieren.
'
' Phase 7b: Auswertungslisten aus den Kennzahlen (tbl_Kennzahl, Datenstand D):
'   L_Vertraege   alle Vertraege mit Kern-KPIs und Ampel
'   L_Risiken     gelbe/rote/graue Vertraege, absteigend nach Risiko-Score
'   L_Auslauf     Auslauf und faellige Verlaengerungsentscheidungen (30/60/90 Tage)
'   L_ImportHistorie  Lesesicht auf tbl_Import (neueste zuerst)
' Auswahl und Reihenfolge: RisikoListe / AuslaufListe (Spezifikation tools/reference_listen.py).
' Ampelspalten: Symbol + Text (Farbsehschwaeche) und bedingte Formatierung.
'==============================================================================
Option Explicit

Public Const SHEET_L_MA As String = "L_Mitarbeiter"
Public Const SHEET_L_PROJEKT As String = "L_Projekte"
Public Const LIST_MA As String = "lstMitarbeiter"
Public Const LIST_PROJEKT As String = "lstProjekte"
Public Const SHEET_L_VERTRAG As String = "L_Vertraege"
Public Const LIST_VERTRAG As String = "lstVertraege"
Public Const SHEET_L_KLAERUNG As String = "L_Klaerung"
Public Const LIST_KLAERUNG As String = "lstKlaerung"
' Spalten der Klaerungsliste, die der Doppelklick liest (1-basiert)
Public Const KL_COL_PERNR As Long = 1
Public Const KL_COL_KONT As Long = 3
Public Const KL_COL_PERIODE As Long = 12
Public Const KL_COL_REGEL As Long = 13
Public Const SHEET_L_RISIKEN As String = "L_Risiken"
Public Const LIST_RISIKEN As String = "lstRisiken"
Public Const SHEET_L_AUSLAUF As String = "L_Auslauf"
Public Const LIST_AUSLAUF As String = "lstAuslauf"
Public Const SHEET_L_IMPORT As String = "L_ImportHistorie"
Public Const LIST_IMPORT As String = "lstImportHistorie"
Public Const SHEET_L_FREIGABE As String = "L_Freigabe"
Public Const LIST_FREIGABE As String = "lstFreigabe"
Public Const SHEET_L_MASSNAHMEN As String = "L_Massnahmen"
Public Const LIST_MASSNAHMEN As String = "lstMassnahmen"
Public Const MN_COL_ID As Long = 2      ' Spalte der Massnahmen-ID (Doppelklick)
Public Const SHEET_L_REGELN As String = "L_Regeln"
Public Const LIST_REGELN As String = "lstRegeln"
Public Const SHEET_L_MA_JAHRESZIELE As String = "L_MaJahresziele"
Public Const LIST_MA_JAHRESZIELE As String = "lstMaJahresziele"
Public Const LMJ_COL_MA As Long = 2     ' Spalte der Personen-ID in L_MaJahresziele (Doppelklick)
Public Const SHEET_L_JAHRESZIELE As String = "L_Jahresziele"
Public Const LIST_JAHRESZIELE As String = "lstJahresziele"
Private Const HEADER_ROW As Long = 4

' Felder von AuslaufInfo (Array, 0-basiert)
Public Const AI_KLASSE_ENDE As Long = 0          ' "30"/"60"/"90" oder ""
Public Const AI_KLASSE_ENTSCHEIDUNG As Long = 1  ' "UEBERFAELLIG"/"30"/"60"/"90" oder ""
Public Const AI_TAGE_ENDE As Long = 2
Public Const AI_TAGE_ENTSCHEIDUNG As Long = 3    ' Empty, wenn keine Entscheidung ansteht
Public Const AI_VERLAENGERUNG As Long = 4        ' Boolean

' Formate (US-Notation, Excel stellt sie landesueblich dar)
Private Const FMT_DATUM As String = "dd.mm.yyyy"
Private Const FMT_ZAHL As String = "#,##0.00"
Private Const FMT_EUR As String = "#,##0"
Private Const FMT_PCT As String = "0.0%"
Private Const FMT_RATE As String = "0.0000"
Private Const FMT_GANZ As String = "0"
Private Const FMT_TEXT As String = "@"

Public Sub RefreshAll()
    RefreshMitarbeiter
    RefreshProjekte
    RefreshAuswertungen
    RefreshImportHistorie
    RefreshFreigabe
    RefreshMassnahmen
End Sub

' Manuelle Zuordnungsregeln der CATS-Klaerung (tbl_CATS_Override); Doppelklick oeffnet die Regel zum Aendern
Public Sub RefreshRegeln()
    Dim tb As clsTable, r As Long, a() As Variant, n As Long, ma As Object, vt As Object, tbM As clsTable
    Dim ziel As String, pk As String
    Set tb = New clsTable
    tb.Init T_CATS_OVERRIDE
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        Set ma = CreateObject("Scripting.Dictionary")
        Set tbM = New clsTable
        tbM.Init T_MITARBEITER
        tbM.Load
        For r = 1 To tbM.RowCount
            pk = modParse.NormKey(tbM.Value(r, COL_PERNR))
            If Len(pk) > 0 And Not ma.Exists(pk) Then _
                ma.Add pk, modMitarbeiter.DisplayName(tbM.Value(r, COL_NACHNAME), tbM.Value(r, COL_VORNAME))
        Next r
        Set vt = RowsById(LoadRows(T_VERTRAG), COL_VERTRAG_ID)
        ReDim a(1 To n, 1 To 9)
        For r = 1 To n
            pk = modParse.NormKey(tb.Value(r, COL_PERNR))
            ziel = CStr(tb.Value(r, COL_VERTRAG_ID))
            a(r, 1) = CStr(tb.Value(r, COL_OVERRIDE_ID))
            a(r, 2) = CStr(tb.Value(r, COL_PERNR))
            If ma.Exists(pk) Then a(r, 3) = ma(pk)
            a(r, 4) = CStr(tb.Value(r, COL_KONTIERUNG))
            a(r, 5) = tb.Value(r, COL_GUELTIG_AB)
            a(r, 6) = tb.Value(r, COL_GUELTIG_BIS)
            a(r, 7) = ziel
            If vt.Exists(ziel) Then
                a(r, 8) = Txt(vt(ziel).Item(COL_BEZEICHNUNG))
            ElseIf ziel = modCatsZuord.V_IGNORIEREN Then
                a(r, 8) = modText.T("LR_IGNORIERT")
            End If
            a(r, 9) = CStr(tb.Value(r, COL_BEGRUENDUNG))
        Next r
    End If
    WriteList SHEET_L_REGELN, LIST_REGELN, modText.T("LISTE_REGELN"), _
              Array("SP_ID", "SP_PERNR", "SP_NAME", "SP_KONTIERUNG", "LR_AB", "LR_BIS", "LR_ZIEL", "SP_BEZEICHNUNG", _
                    "LR_BEGRUENDUNG"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_DATUM, FMT_TEXT, FMT_TEXT, FMT_TEXT), a, n
End Sub

' Alle Massnahmen: offene zuerst nach Faelligkeit, dann erledigte/verworfene
Public Sub RefreshMassnahmen()
    Dim tb As clsTable, r As Long, a() As Variant, n As Long, i As Long, prim() As Double, sec() As String
    Dim order() As Long, bez As Object, tbV As clsTable, st As String, f As Variant
    Set tb = New clsTable
    tb.Init T_MASSNAHME
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        Set bez = CreateObject("Scripting.Dictionary")
        Set tbV = New clsTable
        tbV.Init T_VERTRAG
        tbV.Load
        For r = 1 To tbV.RowCount
            bez(CStr(tbV.Value(r, COL_VERTRAG_ID))) = CStr(tbV.Value(r, COL_BEZEICHNUNG))
        Next r
        ReDim prim(1 To n)
        ReDim sec(1 To n)
        For r = 1 To n
            f = tb.Value(r, COL_FAELLIG)
            If VarType(f) = vbDate Then prim(r) = CDbl(f) Else prim(r) = 2958465
            If Not modMassnahme.IstOffen(CStr(tb.Value(r, COL_STATUS))) Then prim(r) = prim(r) + 3000000
            sec(r) = CStr(tb.Value(r, COL_MASSNAHME_ID))
        Next r
        order = SortOrder(prim, sec)
        ReDim a(1 To n, 1 To 10)
        For i = 1 To n
            r = order(i)
            st = CStr(tb.Value(r, COL_STATUS))
            a(i, 1) = CStr(tb.Value(r, COL_VERTRAG_ID))
            a(i, 2) = CStr(tb.Value(r, COL_MASSNAHME_ID))
            a(i, 3) = CStr(bez(CStr(tb.Value(r, COL_VERTRAG_ID))))
            a(i, 4) = CStr(tb.Value(r, COL_TITEL))
            a(i, 5) = CStr(tb.Value(r, COL_VERANTWORTLICH))
            a(i, 6) = tb.Value(r, COL_FAELLIG)
            a(i, 7) = modMassnahme.StatusText(st)
            If modMassnahme.IstOffen(st) And VarType(tb.Value(r, COL_FAELLIG)) = vbDate Then
                a(i, 8) = CLng(tb.Value(r, COL_FAELLIG) - Date)
                If tb.Value(r, COL_FAELLIG) < Date Then a(i, 9) = modText.T("LST_UEBERFAELLIG")
            End If
            a(i, 10) = CStr(tb.Value(r, COL_ERGEBNIS))
        Next i
    End If
    WriteList SHEET_L_MASSNAHMEN, LIST_MASSNAHMEN, modText.T("LISTE_MASSNAHMEN"), _
              Array("SP_ID", "MN_SP_ID", "SP_BEZEICHNUNG", "MN_TITEL", "MN_VERANTWORTLICH", "MN_FAELLIG", "SP_STATUS", _
                    "MN_SP_TAGE", "MN_SP_HINWEIS", "MN_SP_ERGEBNIS"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_TEXT, FMT_GANZ, FMT_TEXT, FMT_TEXT), _
              a, n
End Sub

' Importierte Entwuerfe, die die automatische Freigabe nicht freigeben konnte (mit Grund)
Public Sub RefreshFreigabe()
    Dim lst As Collection, x As Variant, v As Object, a() As Variant, r As Long, n As Long
    Set lst = modFreigabe.OffeneEntwuerfe()
    n = lst.Count
    If n > 0 Then
        ReDim a(1 To n, 1 To 10)
        For Each x In lst
            Set v = x(0)
            r = r + 1
            a(r, 1) = CStr(v(COL_VERTRAG_ID))
            a(r, 2) = modFreigabe.GrundText(CStr(x(1)), CStr(v(COL_KONTIERUNG)))
            a(r, 3) = CStr(v(COL_BEZEICHNUNG))
            a(r, 4) = CStr(v(COL_KONTIERUNG))
            a(r, 5) = CStr(v(COL_PROJEKT_ID))
            a(r, 6) = CStr(v(COL_VERTRAGSVERANTW))
            a(r, 7) = CStr(v(COL_LIEFERANT_ID))
            a(r, 8) = v(COL_START)
            a(r, 9) = v(COL_ENDE)
            a(r, 10) = CStr(v(COL_SAP_EBELN)) & IIf(Len(CStr(v(COL_SAP_EBELP))) > 0, "/" & v(COL_SAP_EBELP), "")
        Next x
    End If
    WriteList SHEET_L_FREIGABE, LIST_FREIGABE, modText.T("LISTE_FREIGABE"), _
              Array("SP_ID", "SP_GRUND", "SP_BEZEICHNUNG", "SP_KONTIERUNG", "SP_PROJEKT", "SP_VERANTWORTLICH", _
                    "SP_LIEFERANT", "SP_START", "SP_ENDE", "SP_SAP_BESTELLUNG"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_DATUM, FMT_TEXT), _
              a, n
End Sub

' Listen, die auf den Kennzahlen beruhen (nach jeder Neuberechnung)
Public Sub RefreshAuswertungen()
    Dim kz As Collection, vt As Object
    Set kz = LoadRows(T_KENNZAHL)
    Set vt = RowsById(LoadRows(T_VERTRAG), COL_VERTRAG_ID)
    RefreshVertraege kz
    RefreshRisiken kz
    RefreshAuslauf kz, vt
    RefreshJahresziele kz
    RefreshMaJahresziele
End Sub

' Jahresziele je Vertrag und Person zum letzten Buchungstag (tbl_MA_Jahr): schlechteste Ampel zuerst, dann groesste
' Abweichung einer der beiden Hochrechnungen vom Ziel. Doppelklick oeffnet die Pflege (Vertrag, Person in Spalte 2).
Public Sub RefreshMaJahresziele()
    Dim rows As Collection, x As Object, a() As Variant, n As Long, i As Long, prim() As Double, sec() As String
    Dim order() As Long, stich As Variant, vt As Object, vid As String, d1 As Double, d2 As Double
    Set rows = LoadRows(T_MA_JAHR)
    n = rows.Count
    If n > 0 Then
        Set vt = RowsById(LoadRows(T_VERTRAG), COL_VERTRAG_ID)
        ReDim prim(1 To n)
        ReDim sec(1 To n)
        i = 0
        For Each x In rows
            i = i + 1
            d1 = Abs(NumZ(x.Item(COL_QUOTE)) - 1)
            d2 = Abs(NumZ(x.Item(COL_QUOTE_4W)) - 1)
            If d2 > d1 Then d1 = d2
            prim(i) = -(modAmpel.AmpelWert(CStr(x.Item(COL_AMPEL))) * 1000000# + d1 * 1000)
            sec(i) = CStr(x.Item(COL_NAME)) & "|" & CStr(x.Item(COL_VERTRAG_ID))
            If VarType(x.Item(COL_STICHTAG)) = vbDate Then stich = x.Item(COL_STICHTAG)
        Next x
        order = SortOrder(prim, sec)
        ReDim a(1 To n, 1 To 18)
        For i = 1 To n
            Set x = rows(order(i))
            vid = CStr(x.Item(COL_VERTRAG_ID))
            a(i, 1) = vid
            a(i, 2) = CStr(x.Item(COL_MA_ID))
            a(i, 3) = AmpelText(x.Item(COL_AMPEL))
            a(i, 4) = Txt(x.Item(COL_NAME))
            a(i, 5) = Txt(x.Item(COL_MA_ART))
            If vt.Exists(vid) Then a(i, 6) = Txt(vt(vid).Item(COL_BEZEICHNUNG))
            a(i, 7) = x.Item(COL_JAHR)
            a(i, 8) = x.Item(COL_ZIEL_PT)
            a(i, 9) = x.Item(COL_IST_PT)
            a(i, 10) = x.Item(COL_SOLL_BIS_PT)
            a(i, 11) = x.Item(COL_ABW_SOLL_PT)
            a(i, 12) = x.Item(COL_FC_PT)
            a(i, 13) = x.Item(COL_FC_4W_PT)
            a(i, 14) = x.Item(COL_QUOTE)
            a(i, 15) = x.Item(COL_QUOTE_4W)
            a(i, 16) = x.Item(COL_BEDARF_PT_AT)
            a(i, 17) = x.Item(COL_OFFEN_PT)
            a(i, 18) = x.Item(COL_STICHTAG)
        Next i
    End If
    WriteList SHEET_L_MA_JAHRESZIELE, LIST_MA_JAHRESZIELE, modText.T("LISTE_MA_JAHRESZIELE"), _
              Array("SP_ID", "LMJ_PERSON_ID", "SP_AMPEL", "SP_NAME", "SP_ART", "SP_BEZEICHNUNG", "SP_JAHR", "SP_ZIEL_PT", _
                    "LMJ_IST", "LMJ_SOLL", "LMJ_ABW", "LMJ_FC_JAHR", "LMJ_FC_4W", "LMJ_QUOTE_JAHR", "LMJ_QUOTE_4W", _
                    "SP_BEDARF_PT_AT", "LMJ_OFFEN", "LMJ_STICHTAG"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_GANZ, FMT_ZAHL, FMT_ZAHL, FMT_ZAHL, _
                    "+#,##0.00;-#,##0.00;0.00", FMT_ZAHL, FMT_ZAHL, FMT_PCT, FMT_PCT, FMT_RATE, FMT_ZAHL, FMT_DATUM), _
              a, n, "LMJ_HINWEIS", stich, 3
End Sub

' Ampel der Jahreszielindikatoren je Vertrag (schlechtere von JAHRESZIEL_UEBER/UNTER) aus tbl_Ampel_Detail
Private Function JahrAmpeln() As Object
    Dim d As Object, x As Object, ind As String, vid As String, e As String
    Set d = CreateObject("Scripting.Dictionary")
    For Each x In LoadRows(T_AMPEL_DETAIL)
        ind = CStr(x.Item(COL_INDIKATOR))
        If ind = "JAHRESZIEL_UEBER" Or ind = "JAHRESZIEL_UNTER" Then
            vid = CStr(x.Item(COL_VERTRAG_ID))
            e = CStr(x.Item(COL_ERGEBNIS))
            If Not d.Exists(vid) Then
                d.Add vid, e
            ElseIf modAmpel.AmpelWert(e) > modAmpel.AmpelWert(CStr(d(vid))) Or CStr(d(vid)) = modAmpel.NA Then
                If e <> modAmpel.NA Then d(vid) = e
            End If
        End If
    Next x
    Set JahrAmpeln = d
End Function

' Vertraege mit Jahresziel im Jahr des Datenstands, schlechteste Jahresampel zuerst, dann groesste Abweichung
' (Betrag). ampeln: VERTRAG_ID -> Ampelcode (fehlend = NA). Rueckgabe: Collection der Kennzahlzeilen.
Public Function JahreszielListe(ByVal kz As Collection, ByVal ampeln As Object) As Collection
    Dim res As Collection, sel As Collection, x As Object, n As Long, i As Long, prim() As Double, sec() As String
    Dim order() As Long, a As String
    Set res = New Collection
    Set sel = New Collection
    For Each x In kz
        If modMaint.IsNumberValue(x.Item(COL_JAHR_ZIEL_PT)) Then sel.Add x
    Next x
    n = sel.Count
    If n = 0 Then
        Set JahreszielListe = res
        Exit Function
    End If
    ReDim prim(1 To n)
    ReDim sec(1 To n)
    i = 0
    For Each x In sel
        i = i + 1
        a = ""
        If ampeln.Exists(CStr(x.Item(COL_VERTRAG_ID))) Then a = CStr(ampeln(CStr(x.Item(COL_VERTRAG_ID))))
        prim(i) = -(modAmpel.AmpelWert(a) * 1000000# + Abs(NumZ(x.Item(COL_JAHR_ABW_PT))))
        sec(i) = CStr(x.Item(COL_VERTRAG_ID))
    Next x
    order = SortOrder(prim, sec)
    For i = 1 To n
        res.Add sel(order(i))
    Next i
    Set JahreszielListe = res
End Function

Private Function NumZ(ByVal v As Variant) As Double
    If modMaint.IsNumberValue(v) Then NumZ = CDbl(v)
End Function

' Liste L_Jahresziele (Jahr des Datenstands): Ziel, Ist, Forecast zum 31.12., Abweichung, noetige PT je Arbeitstag
Public Sub RefreshJahresziele(Optional ByVal kz As Collection = Nothing)
    Dim lst As Collection, k As Object, a() As Variant, r As Long, n As Long, amp As Object, vid As String
    If kz Is Nothing Then Set kz = LoadRows(T_KENNZAHL)
    Set amp = JahrAmpeln()
    Set lst = JahreszielListe(kz, amp)
    n = lst.Count
    If n > 0 Then
        ReDim a(1 To n, 1 To 14)
        For Each k In lst
            r = r + 1
            vid = CStr(k.Item(COL_VERTRAG_ID))
            a(r, 1) = vid
            If amp.Exists(vid) Then a(r, 2) = AmpelText(amp(vid)) Else a(r, 2) = AmpelText(modAmpel.NA)
            a(r, 3) = Txt(k.Item(COL_BEZEICHNUNG))
            a(r, 4) = Txt(k.Item(COL_PROJEKT_ID))
            a(r, 5) = k.Item(COL_JAHR)
            a(r, 6) = k.Item(COL_JAHR_ZIEL_PT)
            a(r, 7) = k.Item(COL_JAHR_IST_PT)
            a(r, 8) = k.Item(COL_JAHR_FC_PT)
            a(r, 9) = k.Item(COL_JAHR_ABW_PT)
            a(r, 10) = k.Item(COL_JAHR_QUOTE)
            a(r, 11) = k.Item(COL_JAHR_BEDARF_PT_AT)
            a(r, 12) = k.Item(COL_RATE_FC)
            a(r, 13) = k.Item(COL_ENDE)
            a(r, 14) = Txt(k.Item(COL_MA_NAMEN))
        Next k
    End If
    WriteList SHEET_L_JAHRESZIELE, LIST_JAHRESZIELE, modText.T("LISTE_JAHRESZIELE"), _
              Array("SP_ID", "SP_AMPEL", "SP_BEZEICHNUNG", "SP_PROJEKT", "SP_JAHR", "SP_ZIEL_PT", "SP_IST_PT", _
                    "SP_FC_PT_JAHR", "SP_ABW_PT", "SP_FC_QUOTE_ZIEL", "SP_BEDARF_PT_AT", "SP_RATE_FC", "SP_ENDE", _
                    "SP_MITARBEITER"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_GANZ, FMT_ZAHL, FMT_ZAHL, FMT_ZAHL, FMT_ZAHL, FMT_PCT, _
                    FMT_RATE, FMT_RATE, FMT_DATUM, FMT_TEXT), a, n, , KennzahlStand(kz), 2
End Sub

'------------------------------------------------------------------------------
' Auswahl und Reihenfolge (testbar ohne Blaetter)
'------------------------------------------------------------------------------

' Vertraege mit Ampel ROT/GELB/GRAU, absteigend nach RISIKO_SCORE, bei Gleichstand nach VERTRAG_ID.
' kennzahlen: Collection oder Array von Kennzahlzeilen (.Item), Ergebnis: Collection dieser Zeilen
Public Function RisikoListe(ByVal kennzahlen As Variant) As Collection
    Dim sel As Collection, x As Variant, k As Object, a As String, n As Long, prim() As Double, sec() As String
    Dim order() As Long, i As Long, res As Collection
    Set sel = New Collection
    For Each x In kennzahlen
        Set k = x
        a = UCase$(CStr(k.Item(COL_AMPEL)))
        If a = modAmpel.ROT Or a = modAmpel.GELB Or a = modAmpel.GRAU Then sel.Add k
    Next x
    Set res = New Collection
    n = sel.Count
    If n = 0 Then
        Set RisikoListe = res
        Exit Function
    End If
    ReDim prim(1 To n)
    ReDim sec(1 To n)
    For i = 1 To n
        If modMaint.IsNumberValue(sel(i).Item(COL_RISIKO_SCORE)) Then prim(i) = -CDbl(sel(i).Item(COL_RISIKO_SCORE))
        sec(i) = CStr(sel(i).Item(COL_VERTRAG_ID))
    Next i
    order = SortOrder(prim, sec)
    For i = 1 To n
        res.Add sel(order(i))
    Next i
    Set RisikoListe = res
End Function

' Auslauf/Entscheidung eines Vertrags zum Datenstand D; Empty = nicht in L_Auslauf.
' fcQuote = VERL_HINWEIS_FC_QUOTE (Forecast/Budget, ab der "Verlaengerung vermutlich" gilt)
Public Function AuslaufInfo(ByVal k As Object, ByVal verlBedarf As String, ByVal D As Date, _
                            ByVal fcQuote As Double) As Variant
    Dim st As String, tE As Long, klE As String, tEnt As Variant, klEnt As String, verl As Boolean
    Dim q As Variant
    st = UCase$(CStr(k.Item(COL_STATUS)))
    If st <> "AKTIV" And st <> "ENTWURF" Then Exit Function
    If VarType(k.Item(COL_START)) <> vbDate Or VarType(k.Item(COL_ENDE)) <> vbDate Then Exit Function
    tE = CLng(k.Item(COL_ENDE) - D)
    If tE >= 0 Then klE = Klasse(tE)
    tEnt = Empty
    If UCase$(Trim$(verlBedarf)) <> "NEIN" And k.Item(COL_ENDE) > D And VarType(k.Item(COL_ENTSCHEIDUNG_BIS)) = vbDate Then
        tEnt = CLng(k.Item(COL_ENTSCHEIDUNG_BIS) - D)
        If tEnt < 0 Then klEnt = "UEBERFAELLIG" Else klEnt = Klasse(CLng(tEnt))
    End If
    If Len(klE) = 0 And Len(klEnt) = 0 Then Exit Function
    If Len(klEnt) > 0 Then
        q = Quote(k.Item(COL_FC_PT_ENDE), k.Item(COL_BUDGET_PT))
        If Not IsEmpty(q) Then verl = (q >= fcQuote)
        q = Quote(k.Item(COL_FC_EUR_ENDE), k.Item(COL_BUDGET_EUR))
        If Not IsEmpty(q) Then verl = verl Or (q >= fcQuote)
        verl = verl Or (UCase$(CStr(k.Item(COL_TREND))) = "STEIGEND") Or (UCase$(Trim$(verlBedarf)) = "JA")
    End If
    AuslaufInfo = Array(klE, klEnt, tE, tEnt, verl)
End Function

' Zeilen fuer L_Auslauf: Collection von Array(Kennzahlzeile, AuslaufInfo), nach ENDE und VERTRAG_ID sortiert.
' vertraege: VERTRAG_ID -> Vertragszeile (fuer VERL_BEDARF)
Public Function AuslaufListe(ByVal kennzahlen As Variant, ByVal vertraege As Object, ByVal D As Date, _
                             ByVal fcQuote As Double) As Collection
    Dim sel As Collection, x As Variant, k As Object, info As Variant, verl As String, vid As String
    Dim n As Long, i As Long, prim() As Double, sec() As String, order() As Long, res As Collection
    Set sel = New Collection
    For Each x In kennzahlen
        Set k = x
        vid = CStr(k.Item(COL_VERTRAG_ID))
        verl = ""
        If vertraege.Exists(vid) Then verl = CStr(vertraege(vid).Item(COL_VERL_BEDARF))
        info = AuslaufInfo(k, verl, D, fcQuote)
        If Not IsEmpty(info) Then sel.Add Array(k, info)
    Next x
    Set res = New Collection
    n = sel.Count
    If n > 0 Then
        ReDim prim(1 To n)
        ReDim sec(1 To n)
        For i = 1 To n
            prim(i) = CDbl(sel(i)(0).Item(COL_ENDE))
            sec(i) = CStr(sel(i)(0).Item(COL_VERTRAG_ID))
        Next i
        order = SortOrder(prim, sec)
        For i = 1 To n
            res.Add sel(order(i))
        Next i
    End If
    Set AuslaufListe = res
End Function

Private Function Klasse(ByVal tage As Long) As String
    If tage <= 30 Then
        Klasse = "30"
    ElseIf tage <= 60 Then
        Klasse = "60"
    ElseIf tage <= 90 Then
        Klasse = "90"
    End If
End Function

Private Function Quote(ByVal a As Variant, ByVal b As Variant) As Variant
    Quote = Empty
    If Not modMaint.IsNumberValue(a) Or Not modMaint.IsNumberValue(b) Then Exit Function
    If b = 0 Then Exit Function
    Quote = a / b
End Function

' Stabile Sortierung (Mergesort) nach prim aufsteigend, dann sec aufsteigend (binaer); liefert Positionen 1..n
Public Function SortOrder(ByRef prim() As Double, ByRef sec() As String) As Long()
    Dim n As Long, i As Long, a() As Long, tmp() As Long, w As Long, lo As Long, mid_ As Long, hi As Long
    Dim p As Long, q As Long, t As Long
    n = UBound(prim)
    ReDim a(1 To n)
    ReDim tmp(1 To n)
    For i = 1 To n
        a(i) = i
    Next i
    w = 1
    Do While w < n
        lo = 1
        Do While lo <= n
            mid_ = lo + w - 1
            hi = lo + 2 * w - 1
            If mid_ > n Then mid_ = n
            If hi > n Then hi = n
            p = lo
            q = mid_ + 1
            t = lo
            Do While t <= hi
                If p <= mid_ And q <= hi Then
                    If Before(a(q), a(p), prim, sec) Then
                        tmp(t) = a(q)
                        q = q + 1
                    Else
                        tmp(t) = a(p)
                        p = p + 1
                    End If
                ElseIf p <= mid_ Then
                    tmp(t) = a(p)
                    p = p + 1
                Else
                    tmp(t) = a(q)
                    q = q + 1
                End If
                t = t + 1
            Loop
            lo = lo + 2 * w
        Loop
        For i = 1 To n
            a(i) = tmp(i)
        Next i
        w = w * 2
    Loop
    SortOrder = a
End Function

' Steht x echt vor y?
Private Function Before(ByVal x As Long, ByVal y As Long, ByRef prim() As Double, ByRef sec() As String) As Boolean
    If prim(x) < prim(y) Then
        Before = True
    ElseIf prim(x) = prim(y) Then
        Before = (StrComp(sec(x), sec(y), vbBinaryCompare) < 0)
    End If
End Function

'------------------------------------------------------------------------------
' Listen schreiben
'------------------------------------------------------------------------------

Private Function LoadRows(ByVal tableName As String) As Collection
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    Set LoadRows = tb.RowObjects()
End Function

Private Function RowsById(ByVal rows As Collection, ByVal keyCol As String) As Object
    Dim d As Object, x As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbBinaryCompare
    For Each x In rows
        If Not d.Exists(CStr(x.Item(keyCol))) Then d.Add CStr(x.Item(keyCol)), x
    Next x
    Set RowsById = d
End Function

' Anzeige der Ampel: Symbol + Text (Farbe allein reicht nicht, docs Kap. 16.1)
Public Function AmpelText(ByVal code As Variant) As String
    Select Case UCase$(CStr(code))
        Case modAmpel.ROT: AmpelText = ChrW$(&H25CF) & " " & modText.T("LST_AMPEL_ROT")
        Case modAmpel.GELB: AmpelText = ChrW$(&H25B2) & " " & modText.T("LST_AMPEL_GELB")
        Case modAmpel.GRAU: AmpelText = ChrW$(&H25A0) & " " & modText.T("LST_AMPEL_GRAU")
        Case modAmpel.GRUEN: AmpelText = ChrW$(&H25CB) & " " & modText.T("LST_AMPEL_GRUEN")
        Case "": AmpelText = ""
        Case Else: AmpelText = modText.T("LST_AMPEL_NA")
    End Select
End Function

' Datenstand der Kennzahlen (alle Zeilen gleich); ohne Kennzahlen Empty
Private Function KennzahlStand(ByVal kz As Collection) As Variant
    Dim x As Object
    For Each x In kz
        If VarType(x.Item(COL_DATENSTAND)) = vbDate Then
            KennzahlStand = x.Item(COL_DATENSTAND)
            Exit Function
        End If
    Next x
End Function

Private Function Txt(ByVal v As Variant) As String
    If Not IsEmpty(v) And Not IsNull(v) And Not IsError(v) Then Txt = CStr(v)
End Function

' Alle Vertraege mit Kern-KPIs und Ampel. kz = Kennzahlzeilen (Nothing = aus tbl_Kennzahl lesen).
' Wird auch nach dem Speichern eines Vertrags aufgerufen; KPIs stammen aus der letzten Neuberechnung.
Public Sub RefreshVertraege(Optional ByVal kz As Collection = Nothing)
    Dim tb As clsTable, tbZ As clsTable, r As Long, a() As Variant, n As Long, ma As Object, names As Object
    Dim id As String, kd As Object, k As Object, stand As Variant
    If kz Is Nothing Then Set kz = LoadRows(T_KENNZAHL)
    Set kd = RowsById(kz, COL_VERTRAG_ID)
    stand = KennzahlStand(kz)
    Set names = modVertrag.MaNames()
    Set ma = CreateObject("Scripting.Dictionary")
    ma.CompareMode = vbTextCompare
    Set tbZ = New clsTable
    tbZ.Init T_ZUORDNUNG
    tbZ.Load
    For r = 1 To tbZ.RowCount
        If Not (VarType(tbZ.Value(r, COL_AKTIV)) = vbBoolean And tbZ.Value(r, COL_AKTIV) = False) Then
            id = CStr(tbZ.Value(r, COL_VERTRAG_ID))
            ma(id) = ma(id) & IIf(Len(ma(id)) > 0, "; ", "") & names(CStr(tbZ.Value(r, COL_MA_ID)))
        End If
    Next r

    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 24)
        For r = 1 To n
            id = CStr(tb.Value(r, COL_VERTRAG_ID))
            a(r, 1) = id
            a(r, 3) = CStr(tb.Value(r, COL_BEZEICHNUNG))
            a(r, 4) = CStr(tb.Value(r, COL_PROJEKT_ID))
            a(r, 5) = CStr(tb.Value(r, COL_LIEFERANT_ID))
            a(r, 6) = CStr(tb.Value(r, COL_VERTRAGSART))
            a(r, 7) = CStr(tb.Value(r, COL_STATUS))
            a(r, 8) = tb.Value(r, COL_START)
            a(r, 9) = tb.Value(r, COL_ENDE)
            a(r, 10) = tb.Value(r, COL_BUDGET_PT)
            a(r, 11) = tb.Value(r, COL_BUDGET_EUR)
            If kd.Exists(id) Then
                Set k = kd(id)
                a(r, 2) = AmpelText(k.Item(COL_AMPEL))
                a(r, 12) = k.Item(COL_IST_PT)
                a(r, 13) = k.Item(COL_VERBRAUCH_PT_PCT)
                a(r, 14) = k.Item(COL_ZEIT_PCT)
                a(r, 15) = k.Item(COL_BURN_INDEX)
                a(r, 16) = k.Item(COL_RATE_FC)
                a(r, 17) = k.Item(COL_FC_PT_ENDE)
                a(r, 18) = k.Item(COL_FC_EUR_ENDE)
                a(r, 19) = k.Item(COL_FC_ABW_PCT)
                a(r, 20) = k.Item(COL_REICHWEITE_DATUM)
                a(r, 21) = k.Item(COL_RESTREICHWEITE_MONATE)
                a(r, 22) = k.Item(COL_ENTSCHEIDUNG_BIS)
                a(r, 23) = Txt(k.Item(COL_AMPEL_GRUND))
            End If
            a(r, 24) = CStr(ma(id))
        Next r
    End If
    WriteList SHEET_L_VERTRAG, LIST_VERTRAG, modText.T("LISTE_VERTRAEGE"), _
              Array("SP_ID", "SP_AMPEL", "SP_BEZEICHNUNG", "SP_PROJEKT", "SP_LIEFERANT", "SP_ART", "SP_STATUS", "SP_START", _
                    "SP_ENDE", "SP_BUDGET_PT", "SP_BUDGET_EUR", "SP_IST_PT", "SP_VERBRAUCH_PT", "SP_ZEIT_PCT", "SP_BURN_INDEX", _
                    "SP_RATE_FC", "SP_FC_PT", "SP_FC_EUR", "SP_FC_ABW_PCT", "SP_REICHWEITE", "SP_RESTREICHWEITE", _
                    "SP_ENTSCHEIDUNG_BIS", "SP_AMPEL_GRUND", "SP_MITARBEITER"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_DATUM, FMT_ZAHL, _
                    FMT_EUR, FMT_ZAHL, FMT_PCT, FMT_PCT, FMT_ZAHL, FMT_RATE, FMT_ZAHL, FMT_EUR, FMT_PCT, FMT_DATUM, _
                    FmtRestreichweite(), FMT_DATUM, FMT_TEXT, FMT_TEXT), a, n, , stand, 2
End Sub

' Gelbe/rote/graue Vertraege nach Risiko-Score (Managementfragen 10/12, Top-Risiken)
Public Sub RefreshRisiken(Optional ByVal kz As Collection = Nothing)
    Dim lst As Collection, k As Object, a() As Variant, r As Long, n As Long
    If kz Is Nothing Then Set kz = LoadRows(T_KENNZAHL)
    Set lst = RisikoListe(kz)
    n = lst.Count
    If n > 0 Then
        ReDim a(1 To n, 1 To 15)
        For Each k In lst
            r = r + 1
            a(r, 1) = CStr(k.Item(COL_VERTRAG_ID))
            a(r, 2) = AmpelText(k.Item(COL_AMPEL))
            a(r, 3) = r
            a(r, 4) = Txt(k.Item(COL_BEZEICHNUNG))
            a(r, 5) = Txt(k.Item(COL_PROJEKT_ID))
            a(r, 6) = Txt(k.Item(COL_LIEFERANT_ID))
            a(r, 7) = Txt(k.Item(COL_VERTRAGSART))
            a(r, 8) = k.Item(COL_ENDE)
            a(r, 9) = k.Item(COL_BUDGET_EUR)
            a(r, 10) = k.Item(COL_FC_EUR_ENDE)
            a(r, 11) = k.Item(COL_MEHRKOSTEN_EUR)
            a(r, 12) = k.Item(COL_EXPOSURE_EUR)
            a(r, 13) = k.Item(COL_RISIKO_SCORE)
            a(r, 14) = Txt(k.Item(COL_AMPEL_GRUND))
            a(r, 15) = Txt(k.Item(COL_MA_NAMEN))
        Next k
    End If
    WriteList SHEET_L_RISIKEN, LIST_RISIKEN, modText.T("LISTE_RISIKEN"), _
              Array("SP_ID", "SP_AMPEL", "SP_RANG", "SP_BEZEICHNUNG", "SP_PROJEKT", "SP_LIEFERANT", "SP_ART", "SP_ENDE", _
                    "SP_BUDGET_EUR", "SP_FC_EUR", "SP_MEHRKOSTEN", "SP_EXPOSURE", "SP_RISIKO_SCORE", "SP_AMPEL_GRUND", _
                    "SP_MITARBEITER"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_GANZ, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_EUR, FMT_EUR, _
                    FMT_EUR, FMT_EUR, FMT_EUR, FMT_TEXT, FMT_TEXT), a, n, , KennzahlStand(kz), 2
End Sub

' Auslaufende Vertraege und faellige Verlaengerungsentscheidungen (Managementfragen 7/8)
Public Sub RefreshAuslauf(Optional ByVal kz As Collection = Nothing, Optional ByVal vt As Object = Nothing)
    Dim lst As Collection, x As Variant, k As Object, info As Variant, a() As Variant, r As Long, n As Long
    Dim D As Variant, vid As String
    If kz Is Nothing Then Set kz = LoadRows(T_KENNZAHL)
    If vt Is Nothing Then Set vt = RowsById(LoadRows(T_VERTRAG), COL_VERTRAG_ID)
    D = KennzahlStand(kz)
    If VarType(D) = vbDate Then
        Set lst = AuslaufListe(kz, vt, D, modConfig.GetNum("VERL_HINWEIS_FC_QUOTE", 0.9))
    Else
        Set lst = New Collection
    End If
    n = lst.Count
    If n > 0 Then
        ReDim a(1 To n, 1 To 17)
        For Each x In lst
            Set k = x(0)
            info = x(1)
            r = r + 1
            vid = CStr(k.Item(COL_VERTRAG_ID))
            a(r, 1) = vid
            a(r, 2) = AmpelText(k.Item(COL_AMPEL))
            a(r, 3) = Txt(k.Item(COL_BEZEICHNUNG))
            a(r, 4) = Txt(k.Item(COL_PROJEKT_ID))
            a(r, 5) = Txt(k.Item(COL_LIEFERANT_ID))
            a(r, 6) = Txt(k.Item(COL_STATUS))
            a(r, 7) = k.Item(COL_ENDE)
            a(r, 8) = info(AI_TAGE_ENDE)
            a(r, 9) = KlasseText(CStr(info(AI_KLASSE_ENDE)))
            a(r, 10) = k.Item(COL_ENTSCHEIDUNG_BIS)
            a(r, 11) = info(AI_TAGE_ENTSCHEIDUNG)
            a(r, 12) = KlasseText(CStr(info(AI_KLASSE_ENTSCHEIDUNG)))
            If vt.Exists(vid) Then a(r, 13) = Txt(vt(vid).Item(COL_VERL_BEDARF))
            a(r, 14) = IIf(info(AI_VERLAENGERUNG), modText.T("LST_JA"), modText.T("LST_NEIN"))
            a(r, 15) = Quote(k.Item(COL_FC_PT_ENDE), k.Item(COL_BUDGET_PT))
            a(r, 16) = Txt(k.Item(COL_TREND))
            a(r, 17) = Txt(k.Item(COL_MA_NAMEN))
        Next x
    End If
    WriteList SHEET_L_AUSLAUF, LIST_AUSLAUF, modText.T("LISTE_AUSLAUF"), _
              Array("SP_ID", "SP_AMPEL", "SP_BEZEICHNUNG", "SP_PROJEKT", "SP_LIEFERANT", "SP_STATUS", "SP_ENDE", _
                    "SP_TAGE_ENDE", "SP_AUSLAUF", "SP_ENTSCHEIDUNG_BIS", "SP_TAGE_ENTSCHEIDUNG", "SP_ENTSCHEIDUNG", _
                    "SP_VERL_BEDARF", "SP_VERLAENGERUNG", "SP_FC_QUOTE_PT", "SP_TREND", "SP_MITARBEITER"), _
              Array(FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_GANZ, FMT_TEXT, FMT_DATUM, _
                    FMT_GANZ, FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_PCT, FMT_TEXT, FMT_TEXT), a, n, , D, 2
End Sub

Private Function KlasseText(ByVal code As String) As String
    Select Case code
        Case "": KlasseText = ""
        Case "UEBERFAELLIG": KlasseText = modText.T("LST_UEBERFAELLIG")
        Case Else: KlasseText = modText.T("LST_BIS_TAGE", code)
    End Select
End Function

' Restreichweite in Monaten; ueber 60 Monate nur "> 60" (Zahl bleibt sortierbar)
Private Function FmtRestreichweite() As String
    FmtRestreichweite = "[>60]""> 60"";0.0"
End Function

' Importhistorie (neueste zuerst), nur Ansicht
Public Sub RefreshImportHistorie()
    Dim tb As clsTable, r As Long, i As Long, a() As Variant, n As Long, ges As Variant, zu As Variant
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 18)
        For r = n To 1 Step -1
            i = i + 1
            a(i, 1) = Txt(tb.Value(r, COL_IMPORT_ID))
            a(i, 2) = Txt(tb.Value(r, COL_IMPORT_TYP))
            a(i, 3) = tb.Value(r, COL_ZEITPUNKT)
            a(i, 4) = Txt(tb.Value(r, COL_BENUTZER))
            a(i, 5) = Txt(tb.Value(r, COL_STATUS))
            a(i, 6) = Txt(tb.Value(r, COL_DATEINAME))
            a(i, 7) = tb.Value(r, COL_PERIODE_VON)
            a(i, 8) = tb.Value(r, COL_PERIODE_BIS)
            a(i, 9) = tb.Value(r, COL_ZEILEN_GELESEN)
            a(i, 10) = tb.Value(r, COL_ZEILEN_NEU)
            a(i, 11) = tb.Value(r, COL_ZEILEN_GEAENDERT)
            a(i, 12) = tb.Value(r, COL_ZEILEN_ERSETZT)
            a(i, 13) = tb.Value(r, COL_ZEILEN_FEHLER)
            a(i, 14) = tb.Value(r, COL_ZEILEN_OFFEN)
            ges = tb.Value(r, COL_STD_GESAMT)
            zu = tb.Value(r, COL_STD_ZUGEORDNET)
            a(i, 15) = ges
            a(i, 16) = zu
            a(i, 17) = Quote(zu, ges)
            a(i, 18) = Txt(tb.Value(r, COL_BEMERKUNG))
        Next r
    End If
    WriteList SHEET_L_IMPORT, LIST_IMPORT, modText.T("LISTE_IMPORTHISTORIE"), _
              Array("SP_IMPORT_ID", "SP_TYP", "SP_ZEITPUNKT", "SP_BENUTZER", "SP_STATUS", "SP_DATEI", "SP_VON", "SP_BIS", _
                    "SP_ZEILEN_GELESEN", "SP_ZEILEN_NEU", "SP_ZEILEN_GEAENDERT", "SP_ZEILEN_ERSETZT", "SP_ZEILEN_FEHLER", _
                    "SP_ZEILEN_OFFEN", "SP_STD_GESAMT", "SP_STD_ZUGEORDNET", "SP_ZUORDNUNGSQUOTE", "SP_BEMERKUNG"), _
              Array(FMT_TEXT, FMT_TEXT, "dd.mm.yyyy hh:mm", FMT_TEXT, FMT_TEXT, FMT_TEXT, FMT_DATUM, FMT_DATUM, FMT_GANZ, _
                    FMT_GANZ, FMT_GANZ, FMT_GANZ, FMT_GANZ, FMT_GANZ, FMT_ZAHL, FMT_ZAHL, FMT_PCT, FMT_TEXT), a, n, _
              "LISTE_HINWEIS_ANSICHT"
End Sub

Public Sub RefreshMitarbeiter()
    Dim tb As clsTable, r As Long, a() As Variant, n As Long
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 12)
        For r = 1 To n
            a(r, 1) = CStr(tb.Value(r, COL_MA_ID))
            a(r, 2) = CStr(tb.Value(r, COL_PERNR))
            a(r, 3) = CStr(tb.Value(r, COL_NACHNAME))
            a(r, 4) = CStr(tb.Value(r, COL_VORNAME))
            a(r, 5) = CStr(tb.Value(r, COL_MA_ART))
            a(r, 6) = CStr(tb.Value(r, COL_OE))
            a(r, 7) = CStr(tb.Value(r, COL_KOSTENSTELLE))
            a(r, 8) = CStr(tb.Value(r, COL_LIEFERANT_ID))
            a(r, 9) = tb.Value(r, COL_EINTRITT)
            a(r, 10) = tb.Value(r, COL_AUSTRITT)
            a(r, 11) = CStr(tb.Value(r, COL_STATUS))
            a(r, 12) = IIf(tb.Value(r, COL_CATS_RELEVANT) = True, "ja", "nein")
        Next r
    End If
    WriteList SHEET_L_MA, LIST_MA, modText.T("LISTE_MITARBEITER"), _
              Array("SP_ID", "SP_PERNR", "SP_NAME", "SP_VORNAME", "SP_ART", "SP_OE", "SP_KST", "SP_LIEFERANT", _
                    "SP_EINTRITT", "SP_AUSTRITT", "SP_STATUS", "SP_CATS"), _
              Array("@", "@", "@", "@", "@", "@", "@", "@", "dd.mm.yyyy", "dd.mm.yyyy", "@", "@"), a, n
End Sub

Public Sub RefreshProjekte()
    Dim tb As clsTable, tbK As clsTable, r As Long, a() As Variant, n As Long, kont As Object, id As String
    Set kont = CreateObject("Scripting.Dictionary")
    kont.CompareMode = vbTextCompare
    Set tbK = New clsTable
    tbK.Init T_KONTIERUNG
    tbK.Load
    For r = 1 To tbK.RowCount
        id = CStr(tbK.Value(r, COL_PROJEKT_ID))
        kont(id) = kont(id) & IIf(Len(kont(id)) > 0, ", ", "") & tbK.Value(r, COL_KONTIERUNG)
    Next r

    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 6)
        For r = 1 To n
            id = CStr(tb.Value(r, COL_PROJEKT_ID))
            a(r, 1) = id
            a(r, 2) = CStr(tb.Value(r, COL_PROJEKTNAME))
            a(r, 3) = CStr(tb.Value(r, COL_VERANTWORTLICHER))
            a(r, 4) = tb.Value(r, COL_BUDGET_EUR)
            a(r, 5) = CStr(tb.Value(r, COL_STATUS))
            a(r, 6) = CStr(kont(id))
        Next r
    End If
    WriteList SHEET_L_PROJEKT, LIST_PROJEKT, modText.T("LISTE_PROJEKTE"), _
              Array("SP_ID", "SP_PROJEKTNAME", "SP_VERANTWORTLICH", "SP_BUDGET", "SP_STATUS", "SP_KONTIERUNGEN"), _
              Array("@", "@", "@", "#,##0.00", "@", "@"), a, n
End Sub

' Offene CATS-Stunden (modKlaerung.BuildGroups). Liest den ganzen CATS-Bestand; wird nach CATS-Import und
' "CATS neu zuordnen" aufgerufen, nicht bei jedem Speichern.
Public Sub RefreshKlaerung()
    Dim data As Variant, n As Long, ci As Object, st As Object, groups As Collection, g As Variant
    Dim a() As Variant, r As Long
    modImportCATS.LoadExisting data, n, ci
    Set st = modCatsZuord.LoadState()
    Set groups = modKlaerung.BuildGroups(data, n, ci, st, modVertrag.MaNames())
    If groups.Count > 0 Then
        ReDim a(1 To groups.Count, 1 To 13)
        For Each g In groups
            r = r + 1
            a(r, 1) = g(modKlaerung.G_PERNR)
            a(r, 2) = g(modKlaerung.G_NAME)
            a(r, 3) = g(modKlaerung.G_KONT)
            a(r, 4) = g(modKlaerung.G_PROJ)
            a(r, 5) = modImportCATS.PeriodText(CLng(g(modKlaerung.G_PERIODE)))
            a(r, 6) = modKlaerung.GrundText(CStr(g(modKlaerung.G_GRUND)))
            a(r, 7) = g(modKlaerung.G_ANZ)
            a(r, 8) = g(modKlaerung.G_STD)
            a(r, 9) = g(modKlaerung.G_VON)
            a(r, 10) = g(modKlaerung.G_BIS)
            a(r, 11) = Replace(CStr(g(modKlaerung.G_VORSCHLAG)), ",", ", ")
            a(r, 12) = g(modKlaerung.G_PERIODE)
            a(r, 13) = g(modKlaerung.G_GRUND)
        Next g
    End If
    WriteList SHEET_L_KLAERUNG, LIST_KLAERUNG, modText.T("LISTE_KLAERUNG"), _
              Array("SP_PERNR", "SP_NAME", "SP_KONTIERUNG", "SP_PROJEKT", "SP_MONAT", "SP_GRUND", "SP_BUCHUNGEN", _
                    "SP_STUNDEN", "SP_VON", "SP_BIS", "SP_VORSCHLAG", "SP_PERIODE", "SP_REGEL"), _
              Array("@", "@", "@", "@", "@", "@", "0", "#,##0.00", "dd.mm.yyyy", "dd.mm.yyyy", "@", "0", "@"), a, groups.Count
End Sub

' Schreibt Titel, Hinweis und Tabelle auf ein Listenblatt (vorhandener Inhalt wird ersetzt).
' hinweisKey: Text der Hinweiszeile; stand: Datenstand der Kennzahlen (Empty = keiner);
' ampelSpalte: Spalte mit Ampeltexten fuer die bedingte Formatierung (0 = keine)
Private Sub WriteList(ByVal sheetName As String, ByVal listName As String, ByVal title As String, _
                      ByVal headerKeys As Variant, ByVal formats As Variant, ByRef data() As Variant, ByVal rowCount As Long, _
                      Optional ByVal hinweisKey As String = "LISTE_HINWEIS", Optional ByVal stand As Variant, _
                      Optional ByVal ampelSpalte As Long = 0)
    Dim ws As Worksheet, tbl As ListObject, n As Long, j As Long, hdr() As Variant, rng As Range, hinweis As String

    Set ws = ThisWorkbook.Worksheets(sheetName)
    modApp.UnprotectSheet ws
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Delete
    Loop
    ws.Cells.Clear

    n = UBound(headerKeys) - LBound(headerKeys) + 1
    ReDim hdr(1 To 1, 1 To n)
    For j = 1 To n
        hdr(1, j) = modText.T(CStr(headerKeys(LBound(headerKeys) + j - 1)))
        ws.Columns(j).NumberFormat = formats(LBound(formats) + j - 1)
    Next j

    With ws.Range("A1")
        .Value = title
        .Font.Size = 14
        .Font.Bold = True
    End With
    hinweis = modText.T(hinweisKey, Format$(Now, "dd.mm.yyyy hh:nn"))
    If Not IsMissing(stand) Then
        If VarType(stand) = vbDate Then
            hinweis = modText.T("LISTE_DATENSTAND", Format$(stand, "dd.mm.yyyy")) & " " & hinweis
        Else
            hinweis = modText.T("LISTE_OHNE_KENNZAHLEN") & " " & hinweis
        End If
    End If
    With ws.Range("A2")
        .Value = hinweis
        .Font.Italic = True
        .NumberFormat = "@"
    End With
    ws.Rows(HEADER_ROW).NumberFormat = "@"
    ws.Cells(HEADER_ROW, 1).Resize(1, n).Value = hdr

    If rowCount > 0 Then
        ws.Cells(HEADER_ROW + 1, 1).Resize(rowCount, n).Value = data
        Set rng = ws.Cells(HEADER_ROW, 1).Resize(rowCount + 1, n)
    Else
        Set rng = ws.Cells(HEADER_ROW, 1).Resize(1, n)
    End If
    Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    tbl.Name = listName
    tbl.TableStyle = "TableStyleMedium2"
    If rowCount = 0 Then
        Do While tbl.ListRows.Count > 0
            tbl.ListRows(1).Delete
        Loop
    End If
    tbl.Range.Columns.AutoFit
    For j = 1 To n
        If ws.Columns(j).ColumnWidth > 50 Then ws.Columns(j).ColumnWidth = 50
        If ws.Columns(j).ColumnWidth < 10 Then ws.Columns(j).ColumnWidth = 10
    Next j
    If ampelSpalte > 0 Then AmpelFormat ws.Range(ws.Cells(HEADER_ROW + 1, ampelSpalte), ws.Cells(ws.Rows.Count, ampelSpalte))
End Sub

' Bedingte Formatierung der Ampelspalte (wirkt auch nach Sortieren und Filtern)
Public Sub AmpelFormat(ByVal rng As Range)
    rng.FormatConditions.Delete
    AmpelRegel rng, modAmpel.ROT, RGB(255, 199, 206), RGB(156, 0, 6)
    AmpelRegel rng, modAmpel.GELB, RGB(255, 235, 156), RGB(156, 87, 0)
    AmpelRegel rng, modAmpel.GRAU, RGB(217, 217, 217), RGB(64, 64, 64)
    AmpelRegel rng, modAmpel.GRUEN, RGB(198, 239, 206), RGB(0, 97, 0)
End Sub

Private Sub AmpelRegel(ByVal rng As Range, ByVal code As String, ByVal hinten As Long, ByVal schrift As Long)
    Dim fc As Object
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
                                      Formula1:="=" & Chr$(34) & AmpelText(code) & Chr$(34))
    fc.Interior.Color = hinten
    fc.Font.Color = schrift
End Sub
