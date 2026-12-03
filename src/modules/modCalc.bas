Attribute VB_Name = "modCalc"
'==============================================================================
' modCalc - Kennzahlen je Vertrag, Mitarbeiter und Projekt (docs Kap. 13/15), Phase 6a: Ist-Basis
' Spezifikation und Erwartungswerte: tools/reference_calc.py
'
'   msg = Recalculate()                       ' Datenstand ermitteln, rechnen, Ergebnistabellen schreiben
'   Set inp = BuildInputs(...)                ' Eingaben aus Datensaetzen (testbar ohne Tabellen)
'   Set res = CalcAll(inp, D)                 ' -> Dictionary VERTRAG / IST / FC / MA / PROJEKT
'
' Phase 6b: Forecast je Vertrag (Kap. 13) mit Overrides, Korridor, Reichweite, Budgettrend aus Snapshots.
'
' Ergebnisse sind clsRow-Zeilen (Feldname -> Wert, Felder = Spalten der Zieltabelle + interne "_..."-Felder);
' leere Kennzahlen (z. B. Division durch 0) sind Empty.
' Performance: kein Scripting.Dictionary je Vertrag/Mitarbeiter (CreateObject ~0,3 ms); Hilfs-Dictionaries
' werden je Durchgang einmal angelegt und mit RemoveAll wiederverwendet (Scratch).
'==============================================================================
Option Explicit

Private mTimings As Object
Private mIdxV As Object, mIdxMa As Object, mIdxProj As Object     ' Feldindex der Ergebniszeilen
Private mPts As Object, mEurs As Object, mPeriods As Object, mAnz As Object, mMitSoll As Object

'------------------------------------------------------------------------------
' Datenstand
'------------------------------------------------------------------------------

' D ist immer ein Monatsende: manuell -> Monatsende des Datums; sonst Ende des letzten vollstaendig
' importierten CATS-Monats, hoechstens Ende des Vormonats von heute; ohne CATS-Import Ende des Vormonats.
Public Function Datenstand(ByVal manuell As Variant, ByVal catsBis As Variant, ByVal heute As Date) As Date
    Dim cap As Date, d As Date
    If VarType(manuell) = vbDate Then
        Datenstand = DateSerial(Year(manuell), Month(manuell) + 1, 0)
        Exit Function
    End If
    cap = DateSerial(Year(heute), Month(heute), 0)
    If VarType(catsBis) <> vbDate Then
        Datenstand = cap
        Exit Function
    End If
    If catsBis = DateSerial(Year(catsBis), Month(catsBis) + 1, 0) Then
        d = catsBis
    Else
        d = DateSerial(Year(catsBis), Month(catsBis), 0)
    End If
    If d > cap Then d = cap
    Datenstand = d
End Function

' Stichtag der taeglichen Auswertung (Jahresziele je Mitarbeiter): letzter Buchungstag in tbl_CATS, hoechstens heute;
' ohne Buchungen der Datenstand
Public Function CurrentStichtag() As Date
    Dim rng As Range, m As Double
    On Error Resume Next
    Set rng = modData.Lo(T_CATS).ListColumns(COL_DATUM).DataBodyRange
    If Not rng Is Nothing Then m = Application.WorksheetFunction.Max(rng)
    On Error GoTo 0
    If m < 1 Then
        CurrentStichtag = CurrentDatenstand()
    ElseIf Int(m) > CDbl(Date) Then
        CurrentStichtag = Date
    Else
        CurrentStichtag = CDate(Int(m))
    End If
End Function

Public Function CurrentDatenstand() As Date
    Dim manuell As Variant, d As Date, tb As clsTable, r As Long, bis As Variant
    If modParse.TryParseDate(modConfig.GetValue("DATENSTAND_MANUELL", Empty), "", d) Then manuell = d
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_IMPORT_TYP)) = modImportCATS.IMPORT_TYP And CStr(tb.Value(r, COL_STATUS)) <> "ABGEBROCHEN" Then
            If VarType(tb.Value(r, COL_PERIODE_BIS)) = vbDate Then
                If IsEmpty(bis) Then
                    bis = tb.Value(r, COL_PERIODE_BIS)
                ElseIf tb.Value(r, COL_PERIODE_BIS) > bis Then
                    bis = tb.Value(r, COL_PERIODE_BIS)
                End If
            End If
        End If
    Next r
    CurrentDatenstand = Datenstand(manuell, bis, Date)
End Function

'------------------------------------------------------------------------------
' Eingaben
'------------------------------------------------------------------------------

Private Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbBinaryCompare   ' Schluessel exakt wie in der Referenz
    Set NewDict = d
End Function

' Leeres Hilfs-Dictionary: beim ersten Aufruf angelegt, danach geleert
Private Function Scratch(ByRef d As Object) As Object
    If d Is Nothing Then Set d = NewDict() Else d.RemoveAll
    Set Scratch = d
End Function

' Ergebniszeile: Spalten der Zieltabelle plus interne Felder ("_MS" Monatsliste, "_GRUENDE" Ampelcodes)
Private Function NewResult(ByVal tableName As String) As clsRow
    Dim idx As Object, f As Variant, r As clsRow
    Select Case tableName
        Case T_KENNZAHL: Set idx = mIdxV
        Case T_MA_KENNZAHL: Set idx = mIdxMa
        Case Else: Set idx = mIdxProj
    End Select
    If idx Is Nothing Then
        Set idx = NewDict()
        For Each f In modSchema.TableColumns(tableName)
            idx(CStr(f)) = idx.Count
        Next f
        If tableName = T_KENNZAHL Then idx("_MS") = idx.Count
        idx("_GRUENDE") = idx.Count
        Select Case tableName
            Case T_KENNZAHL: Set mIdxV = idx
            Case T_MA_KENNZAHL: Set mIdxMa = idx
            Case Else: Set mIdxProj = idx
        End Select
    End If
    Set r = New clsRow
    r.Init idx
    Set NewResult = r
End Function

' Tabellenzeilen als clsRow (kein Dictionary je Zeile)
Private Function RecordsOf(ByVal tableName As String) As Collection
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    Set RecordsOf = tb.RowObjects()
End Function

Public Function LoadInputs() As Object
    Dim saison As Object, rec As Object, cfg As Object
    Set saison = NewDict()
    If modConfig.GetBool("FC_SAISON_AKTIV", False) Then
        For Each rec In RecordsOf(T_SAISON)
            If modMaint.IsNumberValue(rec.Item(COL_MONAT)) And modMaint.IsNumberValue(rec.Item(COL_FAKTOR_AKTIV)) Then
                saison(CLng(rec.Item(COL_MONAT))) = CDbl(rec.Item(COL_FAKTOR_AKTIV))
            End If
        Next rec
    End If
    Set cfg = NewDict()
    cfg("VORLAUF") = modConfig.GetNum("BESCHAFF_VORLAUF_TAGE", 42)
    cfg("BURN_MIN") = modConfig.GetNum("BURN_MIN_ZEIT_PCT", 0.1)
    cfg("TREND") = modConfig.GetNum("TREND_SCHWELLE", 0.05)
    cfg("W3") = modConfig.GetNum("FC_GEWICHT_3M", 0.5)
    cfg("W6") = modConfig.GetNum("FC_GEWICHT_6M", 0.3)
    cfg("WG") = modConfig.GetNum("FC_GEWICHT_GES", 0.2)
    cfg("FC_MIN") = modConfig.GetNum("FC_MIN_MONATE_IST", 3)
    cfg("UNTERAUSSCH") = modConfig.GetNum("UNTERAUSSCH_MIN_ZEIT_PCT", 0.25)
    cfg("STD") = modConfig.GetNum("STD_JE_PT_DEFAULT", 8)
    Dim ziele As Collection, einzel As Collection, stich As Date, z As Object, brauchtEinzel As Boolean
    Set ziele = RecordsOf(T_JAHRESZIEL)
    Set LoadInputs = BuildInputs(RecordsOf(T_VERTRAG), RecordsOf(T_ZUORDNUNG), RecordsOf(T_MITARBEITER), _
                                 RecordsOf(T_PROJEKT), RecordsOf(T_CATS_MONAT), saison, cfg, _
                                 RecordsOf(T_KONDITION), RecordsOf(T_FORECASTOVERRIDE), RecordsOf(T_SNAPSHOT), ziele)
    ' Jahresziele je Vertrag und Person: Einzelbuchungen nur laden, wenn es Ziele fuer das Jahr des Stichtags gibt
    stich = CurrentStichtag()
    For Each z In ziele
        If modMaint.IsNumberValue(z.Item(COL_JAHR)) And Len(CStr(z.Item(COL_MA_ID))) > 0 Then
            If CLng(z.Item(COL_JAHR)) = Year(stich) Then brauchtEinzel = True
        End If
    Next z
    If brauchtEinzel Then Set einzel = RecordsOf(T_CATS) Else Set einzel = New Collection
    SetMaJahrInputs LoadInputs, ziele, einzel, stich, modConfig.GetBool("INTERN_PERSONENBEZUG", True)
End Function

' Eingaben der Jahresziele je Vertrag und Person (Kap. 13.12b), Jahr des Stichtags:
'   "MAJZ"    "VERTRAG_ID|MA_ID" -> Ziel PT (Zeilen mit Person, Vertrag wird berechnet; erster Eintrag gilt)
'   "MAJIST"  "VERTRAG_ID|MA_ID" -> Ist PT bis zum Stichtag; "MAJIST4" dasselbe ab Stichtag - 27 Tage
'   "MAJISTM" "VERTRAG_ID|MA_ID|Monat" -> Ist PT des Monats; "MAJOFFEN" MA_ID -> offene PT (OFFEN*) der Person
'   "STICHTAG", "INTERN_PB"
Public Sub SetMaJahrInputs(ByVal inp As Object, ByVal ziele As Collection, ByVal einzel As Collection, _
                           ByVal stich As Date, ByVal internPersonenbezug As Boolean)
    Dim d As Object, ist As Object, ist4 As Object, istM As Object, offen As Object, mas As Object, rec As Object
    Dim y As Long, j0 As Date, s28 As Date, ma As String, vid As String, key As String, dd As Variant, pt As Double
    y = Year(stich)
    j0 = DateSerial(y, 1, 1)
    s28 = stich - 27
    Set d = NewDict()
    Set mas = NewDict()
    For Each rec In ziele
        ma = CStr(rec.Item(COL_MA_ID))
        vid = CStr(rec.Item(COL_VERTRAG_ID))
        If Len(ma) > 0 And modMaint.IsNumberValue(rec.Item(COL_JAHR)) And modMaint.IsNumberValue(rec.Item(COL_ZIEL_PT)) Then
            If CLng(rec.Item(COL_JAHR)) = y And inp("IDS").Exists(vid) Then
                key = vid & "|" & ma
                If Not d.Exists(key) Then d.Add key, CDbl(rec.Item(COL_ZIEL_PT))
                mas(ma) = True
            End If
        End If
    Next rec
    Set ist = NewDict()
    Set ist4 = NewDict()
    Set istM = NewDict()
    Set offen = NewDict()
    If d.Count > 0 Then
        For Each rec In einzel
            ma = CStr(rec.Item(COL_MA_ID))
            If mas.Exists(ma) Then
                dd = rec.Item(COL_DATUM)
                If VarType(dd) = vbDate Then
                    If dd >= j0 And dd <= stich Then
                        vid = CStr(rec.Item(COL_VERTRAG_ID))
                        pt = Num(rec.Item(COL_PT))
                        If Left$(vid, Len(modCatsZuord.V_OFFEN)) = modCatsZuord.V_OFFEN Then
                            offen(ma) = offen(ma) + pt
                        Else
                            key = vid & "|" & ma
                            If d.Exists(key) Then
                                ist(key) = ist(key) + pt
                                istM(key & "|" & Month(dd)) = istM(key & "|" & Month(dd)) + pt
                                If dd >= s28 Then ist4(key) = ist4(key) + pt
                            End If
                        End If
                    End If
                End If
            End If
        Next rec
    End If
    Set inp("MAJZ") = d
    Set inp("MAJIST") = ist
    Set inp("MAJIST4") = ist4
    Set inp("MAJISTM") = istM
    Set inp("MAJOFFEN") = offen
    inp("STICHTAG") = stich
    inp("INTERN_PB") = internPersonenbezug
End Sub

' Nachschlagetabellen. saison: Kalendermonat -> Faktor (leer = Saison aus);
' cfg: VORLAUF, BURN_MIN, TREND, W3, W6, WG, FC_MIN. Konditionen, Forecast-Overrides, Snapshots optional.
Public Function BuildInputs(ByVal vertraege As Collection, ByVal zuordnungen As Collection, _
                            ByVal mitarbeiter As Collection, ByVal projekte As Collection, ByVal monat As Collection, _
                            ByVal saison As Object, ByVal cfg As Object, Optional ByVal konditionen As Collection = Nothing, _
                            Optional ByVal overrides As Collection = Nothing, _
                            Optional ByVal snapshots As Collection = Nothing, _
                            Optional ByVal jahresziele As Collection = Nothing) As Object
    Dim inp As Object, rec As Object, ids As Object, vs As Collection, vid As String, d As Object, per As Long
    Dim a As Variant, eur As Variant, mvp As Object, key As String

    Set inp = NewDict()
    Set vs = New Collection
    Set ids = NewDict()
    For Each rec In vertraege
        vid = CStr(rec.Item(COL_VERTRAG_ID))
        If Len(vid) > 0 And Not IsFalse(rec.Item(COL_AKTIV)) And UCase$(CStr(rec.Item(COL_STATUS))) <> "STORNIERT" Then
            If Not ids.Exists(vid) Then
                vs.Add rec
                ids.Add vid, rec
            End If
        End If
    Next rec
    inp.Add "V", vs
    inp.Add "IDS", ids
    ' alle Vertraege (auch stornierte) fuer Vorgaengerketten
    Set d = NewDict()
    For Each rec In vertraege
        If Len(CStr(rec.Item(COL_VERTRAG_ID))) > 0 And Not d.Exists(CStr(rec.Item(COL_VERTRAG_ID))) Then d.Add CStr(rec.Item(COL_VERTRAG_ID)), rec
    Next rec
    inp.Add "ALLV", d

    Set d = NewDict()
    For Each rec In zuordnungen
        vid = CStr(rec.Item(COL_VERTRAG_ID))
        If Not d.Exists(vid) Then d.Add vid, New Collection
        d(vid).Add rec
    Next rec
    inp.Add "ZU_V", d
    inp.Add "ZU", zuordnungen

    Set d = NewDict()
    For Each rec In mitarbeiter
        If Not d.Exists(CStr(rec.Item(COL_MA_ID))) Then d.Add CStr(rec.Item(COL_MA_ID)), rec
    Next rec
    inp.Add "MA", d

    Set d = NewDict()
    For Each rec In projekte
        If Not d.Exists(CStr(rec.Item(COL_PROJEKT_ID))) Then d.Add CStr(rec.Item(COL_PROJEKT_ID)), rec
    Next rec
    inp.Add "PROJ", d

    ' Ist je Vertrag und Periode: MON_VP("VID|PERIODE") = Array(PT, EUR, EUR vorhanden, Stunden),
    ' MON_V(VID) = Collection der Perioden (kein Dictionary je Vertrag)
    Set d = NewDict()
    Set mvp = NewDict()
    For Each rec In monat
        vid = CStr(rec.Item(COL_VERTRAG_ID))
        If ids.Exists(vid) And modMaint.IsNumberValue(rec.Item(COL_PERIODE)) Then
            per = CLng(rec.Item(COL_PERIODE))
            key = vid & "|" & per
            If mvp.Exists(key) Then
                a = mvp(key)
            Else
                a = Array(0#, 0#, False, 0#)
                If Not d.Exists(vid) Then d.Add vid, New Collection
                d(vid).Add per
            End If
            a(0) = a(0) + Num(rec.Item(COL_PT))
            a(3) = a(3) + Num(rec.Item(COL_STUNDEN))
            eur = rec.Item(COL_EUR)
            If modMaint.IsNumberValue(eur) Then
                a(1) = a(1) + CDbl(eur)
                a(2) = True
            End If
            mvp(key) = a
        End If
    Next rec
    inp.Add "MON_V", d
    inp.Add "MON_VP", mvp
    inp.Add "MON", monat

    ' Monatswerte je Mitarbeiter (nur berechnete Vertraege), damit die MA-Auswertung nicht je MA alle Zeilen liest
    Set d = NewDict()
    For Each rec In monat
        If ids.Exists(CStr(rec.Item(COL_VERTRAG_ID))) And Len(CStr(rec.Item(COL_MA_ID))) > 0 And modMaint.IsNumberValue(rec.Item(COL_PERIODE)) Then
            If Not d.Exists(CStr(rec.Item(COL_MA_ID))) Then d.Add CStr(rec.Item(COL_MA_ID)), New Collection
            d(CStr(rec.Item(COL_MA_ID))).Add rec
        End If
    Next rec
    inp.Add "MON_MA", d

    ' offene Stunden je Mitarbeiter: Collection von Array(Periode, Stunden) (Datenqualitaet),
    ' Zuordnungen je Mitarbeiter (Ampeln)
    Set d = NewDict()
    For Each rec In monat
        If CStr(rec.Item(COL_VERTRAG_ID)) = modCatsZuord.V_OFFEN And Len(CStr(rec.Item(COL_MA_ID))) > 0 And _
           modMaint.IsNumberValue(rec.Item(COL_PERIODE)) Then
            If Not d.Exists(CStr(rec.Item(COL_MA_ID))) Then d.Add CStr(rec.Item(COL_MA_ID)), New Collection
            d(CStr(rec.Item(COL_MA_ID))).Add Array(CLng(rec.Item(COL_PERIODE)), Num(rec.Item(COL_STUNDEN)))
        End If
    Next rec
    inp.Add "OFFEN_MA", d
    Set d = NewDict()
    For Each rec In zuordnungen
        If Not d.Exists(CStr(rec.Item(COL_MA_ID))) Then d.Add CStr(rec.Item(COL_MA_ID)), New Collection
        d(CStr(rec.Item(COL_MA_ID))).Add rec
    Next rec
    inp.Add "ZU_MA", d

    ' Tagessaetze je Vertrag: Array(ab, bis, Satz)
    Set d = NewDict()
    If Not konditionen Is Nothing Then
        For Each rec In konditionen
            vid = CStr(rec.Item(COL_VERTRAG_ID))
            If VarType(rec.Item(COL_GUELTIG_AB)) = vbDate And modMaint.IsNumberValue(rec.Item(COL_TAGESSATZ)) Then
                If Not d.Exists(vid) Then d.Add vid, New Collection
                d(vid).Add Array(rec.Item(COL_GUELTIG_AB), DateOrEmpty(rec.Item(COL_GUELTIG_BIS)), CDbl(rec.Item(COL_TAGESSATZ)))
            End If
        Next rec
    End If
    inp.Add "KOND", d
    ' Forecast-Overrides je Vertrag (Tabellenreihenfolge)
    Set d = NewDict()
    If Not overrides Is Nothing Then
        For Each rec In overrides
            vid = CStr(rec.Item(COL_VERTRAG_ID))
            If Not d.Exists(vid) Then d.Add vid, New Collection
            d(vid).Add rec
        Next rec
    End If
    inp.Add "OV", d
    ' Snapshots je Vertrag: Array(Datenstand, FC_EUR_ENDE)
    Set d = NewDict()
    If Not snapshots Is Nothing Then
        For Each rec In snapshots
            vid = CStr(rec.Item(COL_VERTRAG_ID))
            If VarType(rec.Item(COL_DATENSTAND)) = vbDate And modMaint.IsNumberValue(rec.Item(COL_FC_EUR_ENDE)) Then
                If Not d.Exists(vid) Then d.Add vid, New Collection
                d(vid).Add Array(rec.Item(COL_DATENSTAND), CDbl(rec.Item(COL_FC_EUR_ENDE)))
            End If
        Next rec
    End If
    inp.Add "SNAP", d
    ' Jahresziele: "VERTRAG_ID|JAHR" -> Summe der Ziel-PT (ueber die Personen des Vertrags)
    Set d = NewDict()
    If Not jahresziele Is Nothing Then
        For Each rec In jahresziele
            If modMaint.IsNumberValue(rec.Item(COL_JAHR)) And modMaint.IsNumberValue(rec.Item(COL_ZIEL_PT)) Then
                key = CStr(rec.Item(COL_VERTRAG_ID)) & "|" & CLng(rec.Item(COL_JAHR))
                d(key) = d(key) + CDbl(rec.Item(COL_ZIEL_PT))     ' Summe ueber die Personen des Vertrags
            End If
        Next rec
    End If
    inp.Add "JZ", d
    inp.Add "SAISON", saison
    inp.Add "CFG", cfg
    Set BuildInputs = inp
End Function

Private Function IsFalse(ByVal v As Variant) As Boolean
    If VarType(v) = vbBoolean Then IsFalse = (v = False)
End Function

Private Function Num(ByVal v As Variant) As Double
    If modMaint.IsNumberValue(v) Then Num = CDbl(v)
End Function

Private Function NumOrEmpty(ByVal v As Variant) As Variant
    If modMaint.IsNumberValue(v) Then NumOrEmpty = CDbl(v) Else NumOrEmpty = Empty
End Function

Private Function DateOrEmpty(ByVal v As Variant) As Variant
    If VarType(v) = vbDate Then DateOrEmpty = v Else DateOrEmpty = Empty
End Function

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

Public Function Periode(ByVal d As Date) As Long
    Periode = Year(d) * 100 + Month(d)
End Function

Private Function NextPer(ByVal p As Long) As Long
    If p Mod 100 < 12 Then NextPer = p + 1 Else NextPer = (p \ 100 + 1) * 100 + 1
End Function

Private Function PrevPer(ByVal p As Long) As Long
    If p Mod 100 > 1 Then PrevPer = p - 1 Else PrevPer = (p \ 100 - 1) * 100 + 12
End Function

Private Function PerStart(ByVal p As Long) As Date
    PerStart = DateSerial(p \ 100, p Mod 100, 1)
End Function

Private Function PerEnd(ByVal p As Long) As Date
    PerEnd = DateSerial(p \ 100, p Mod 100 + 1, 0)
End Function

Private Function MinD(ByVal a As Date, ByVal b As Date) As Date
    If a < b Then MinD = a Else MinD = b
End Function

Private Function MaxD(ByVal a As Date, ByVal b As Date) As Date
    If a > b Then MaxD = a Else MaxD = b
End Function

Private Function AT(ByVal von As Date, ByVal bis As Date) As Double
    If von <= bis Then AT = modCalendar.Arbeitstage(von, bis)
End Function

' a / b; leer, wenn a leer oder b leer/0
Private Function Div(ByVal a As Variant, ByVal b As Variant) As Variant
    Div = Empty
    If IsEmpty(a) Or IsEmpty(b) Then Exit Function
    If b = 0 Then Exit Function
    Div = a / b
End Function

'------------------------------------------------------------------------------
' Berechnung
'------------------------------------------------------------------------------

' Ergebnis: Dictionary mit "VERTRAG" (VERTRAG_ID -> Felder), "IST" (VERTRAG_ID|PERIODE -> Felder),
' "MA" (MA_ID -> Felder), "PROJEKT" (PROJEKT_ID -> Felder)
' Rechnet in getrennten Durchgaengen; LastTimings enthaelt danach die Dauer je Durchgang (Performance-Test).
Public Function CalcAll(ByVal inp As Object, ByVal D As Date) As Object
    Dim maMon As Object
    Dim res As Object, vRes As Object, ist As Object, fc As Object, v As Object, o As Object, t As Double
    Set mTimings = NewDict()
    Set res = NewDict()
    Set vRes = NewDict()
    Set ist = NewDict()
    Set fc = NewDict()
    t = Timer
    For Each v In inp("V")
        vRes.Add CStr(v.Item(COL_VERTRAG_ID)), CalcVertrag(v, inp, D, ist)
    Next v
    t = Lap("Kennzahlen", t)
    For Each v In inp("V")
        Forecast v, vRes(CStr(v.Item(COL_VERTRAG_ID))), inp, D, fc
    Next v
    t = Lap("Forecast", t)
    For Each v In inp("V")
        Set o = vRes(CStr(v.Item(COL_VERTRAG_ID)))
        Budgettrend CStr(v.Item(COL_VERTRAG_ID)), o, inp, D
        If o.Exists("_MS") Then o.Remove "_MS"
    Next v
    t = Lap("Budgettrend", t)
    res.Add "JAHR", CalcJahre(inp, D, vRes, ist, fc)
    t = Lap("Jahresziele", t)
    res.Add "VERTRAG", vRes
    res.Add "IST", ist
    res.Add "FC", fc
    Set maMon = NewDict()
    res.Add "MA", CalcMitarbeiter(inp, D, vRes, maMon)
    res.Add "MA_MONAT", maMon
    t = Lap("Mitarbeiter", t)
    res.Add "PROJEKT", CalcProjekte(inp, D, vRes)
    t = Lap("Projekte", t)
    Set maMon = NewDict()
    res.Add "MA_JAHR", CalcMaJahre(inp, maMon)
    res.Add "MA_JAHR_MONAT", maMon
    t = Lap("Jahresziele Mitarbeiter", t)
    Set CalcAll = res
End Function

' Jahresziele (docs Kap. 13a, Spezifikation reference_calc.jahre): je Vertrag und Kalenderjahr der Laufzeit
' Ziel, Ist, Ist + Forecast; setzt JAHR_* der Kennzahlen fuer das Jahr von D.
' Ergebnis: "VERTRAG_ID|JAHR" -> Array (Feldreihenfolge JahrFelder)
Private Function CalcJahre(ByVal inp As Object, ByVal D As Date, ByVal vRes As Object, ByVal ist As Object, _
                           ByVal fc As Object) As Object
    Dim res As Object, sumI As Object, sumF As Object, k As Variant, row As Variant, key As String
    Dim v As Object, o As Object, vid As String, S As Date, E As Date, y As Long, j0 As Date, j1 As Date
    Dim ziel As Variant, ip As Double, fp As Double, rat As Double, von As Date, bis As Date, st As String
    Dim abw As Variant, rest As Variant, bedarf As Variant, f As Variant

    Set res = NewDict()
    Set sumI = NewDict()
    Set sumF = NewDict()
    For Each k In ist.Keys
        row = ist(k)
        key = row(0) & "|" & (CLng(row(1)) \ 100)
        sumI(key) = sumI(key) + Num(row(3))
    Next k
    For Each k In fc.Keys
        row = fc(k)
        key = row(0) & "|" & (CLng(row(1)) \ 100)
        sumF(key) = sumF(key) + Num(row(3))
    Next k
    For Each v In inp("V")
        vid = CStr(v.Item(COL_VERTRAG_ID))
        Set o = vRes(vid)
        For Each f In Array(COL_JAHR, COL_JAHR_ZIEL_PT, COL_JAHR_IST_PT, COL_JAHR_FC_PT, COL_JAHR_ABW_PT, COL_JAHR_QUOTE, _
                            COL_JAHR_BEDARF_PT_AT)
            o.Item(f) = Empty
        Next f
        If VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate Then
            S = v.Item(COL_START)
            E = v.Item(COL_ENDE)
            For y = Year(S) To Year(E)
                key = vid & "|" & y
                ip = Num(sumI(key))
                fp = ip + Num(sumF(key))
                If inp("JZ").Exists(key) Then ziel = inp("JZ")(key) Else ziel = Empty
                j0 = DateSerial(y, 1, 1)
                j1 = DateSerial(y, 12, 31)
                von = MaxD(MaxD(D + 1, S), j0)
                bis = MinD(E, j1)
                rat = AT(von, bis)
                abw = Empty: rest = Empty: bedarf = Empty
                If Not IsEmpty(ziel) Then
                    abw = fp - ziel
                    rest = ziel - ip
                    If rat > 0 Then bedarf = rest / rat
                End If
                If j1 <= D Then
                    st = "ABGESCHLOSSEN"
                ElseIf j0 > D Then
                    st = "GEPLANT"
                Else
                    st = "LAUFEND"
                End If
                res.Add key, Array(vid, y, ziel, ip, fp, abw, Div(fp, ziel), rest, rat, bedarf, st)
                If y = Year(D) Then
                    o.Item(COL_JAHR) = y
                    o.Item(COL_JAHR_ZIEL_PT) = ziel
                    o.Item(COL_JAHR_IST_PT) = ip
                    o.Item(COL_JAHR_FC_PT) = fp
                    o.Item(COL_JAHR_ABW_PT) = abw
                    o.Item(COL_JAHR_QUOTE) = Div(fp, ziel)
                    o.Item(COL_JAHR_BEDARF_PT_AT) = bedarf
                End If
            Next y
        End If
    Next v
    Set CalcJahre = res
End Function

' Jahresziele je Vertrag und Person zum Stichtag (docs Kap. 13.12b, Spezifikation reference_calc.ma_jahr).
' Ergebnis: "VERTRAG_ID|MA_ID" -> Array (Feldreihenfolge MaJahrFelder); AMPEL setzt modAmpel.ApplyMaJahr.
' Monatsverlauf in mon ("VERTRAG_ID|MA_ID|PERIODE" -> Array nach MaJahrMonatFelder).
Private Function CalcMaJahre(ByVal inp As Object, ByVal mon As Object) As Object
    Dim res As Object, k As Variant, m As Object, v As Object, z As Object, S As Date, y As Long, j0 As Date, j1 As Date
    Dim von As Date, bis As Date, ab As Date, zb As Date, hatZu As Boolean, p As Long, vid As String, ma As String
    Dim ist As Double, ist4 As Double, atB As Double, atR As Double, atG As Double, at4 As Double, r0 As Date, v4 As Date
    Dim tempo As Variant, tempo4 As Variant, fc As Double, fc4 As Double, ziel As Double, soll As Variant, abw As Variant
    Dim bedarf As Variant, nm As String, art As String, mo As Long, m0 As Date, mEnde As Date, b As Date
    Dim ik As Variant, fk As Variant, f4 As Variant, sk As Variant, kum As Double, rest As Double
    Set res = NewDict()
    If Not inp.Exists("MAJZ") Then
        Set CalcMaJahre = res
        Exit Function
    End If
    S = inp("STICHTAG")
    y = Year(S)
    j0 = DateSerial(y, 1, 1)
    j1 = DateSerial(y, 12, 31)
    For Each k In inp("MAJZ").Keys
        p = InStr(CStr(k), "|")
        vid = Left$(CStr(k), p - 1)
        ma = Mid$(CStr(k), p + 1)
        Set v = inp("IDS")(vid)
        nm = ""
        art = ""
        von = j0
        bis = j1
        If VarType(v.Item(COL_START)) = vbDate Then von = MaxD(von, v.Item(COL_START))
        If VarType(v.Item(COL_ENDE)) = vbDate Then bis = MinD(bis, v.Item(COL_ENDE))
        If inp("MA").Exists(ma) Then
            Set m = inp("MA")(ma)
            nm = modMitarbeiter.DisplayName(m.Item(COL_NACHNAME), m.Item(COL_VORNAME))
            art = CStr(m.Item(COL_MA_ART))
            If VarType(m.Item(COL_EINTRITT)) = vbDate Then von = MaxD(von, m.Item(COL_EINTRITT))
            If VarType(m.Item(COL_AUSTRITT)) = vbDate Then bis = MinD(bis, m.Item(COL_AUSTRITT))
        End If
        If art = "INTERN" And Not inp("INTERN_PB") Then GoTo Naechster
        ' Gueltigkeit der Zuordnung(en) von Vertrag und Person: fruehestes Ab, spaetestes Bis (leer = offen)
        hatZu = False
        ab = j1
        zb = j0
        If inp("ZU_V").Exists(vid) Then
            For Each z In inp("ZU_V")(vid)
                If CStr(z.Item(COL_MA_ID)) = ma And Not IsFalse(z.Item(COL_AKTIV)) Then
                    hatZu = True
                    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then ab = MinD(ab, z.Item(COL_GUELTIG_AB)) Else ab = MinD(ab, j0)
                    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then zb = MaxD(zb, z.Item(COL_GUELTIG_BIS)) Else zb = MaxD(zb, j1)
                End If
            Next z
        End If
        If hatZu Then
            von = MaxD(von, ab)
            bis = MinD(bis, zb)
        End If
        ziel = inp("MAJZ")(k)
        ist = Num(inp("MAJIST")(k))
        ist4 = Num(inp("MAJIST4")(k))
        atB = 0: atR = 0: atG = 0: at4 = 0
        If S >= von Then atB = AT(von, S)
        r0 = MaxD(S + 1, von)
        If bis >= r0 Then atR = AT(r0, bis)
        If bis >= von Then atG = AT(von, bis)
        v4 = MaxD(von, S - 27)
        If S >= v4 Then at4 = AT(v4, S)
        If atB > 0 Then tempo = ist / atB Else tempo = Empty
        If at4 > 0 Then tempo4 = ist4 / at4 Else tempo4 = Empty
        fc = ist + Num(tempo) * atR
        fc4 = ist + Num(tempo4) * atR
        soll = Empty: abw = Empty: bedarf = Empty
        If atG > 0 Then
            soll = ziel * atB / atG
            abw = ist - soll
        End If
        If atR > 0 Then bedarf = (ziel - ist) / atR
        res.Add CStr(k), Array(vid, ma, nm, art, y, S, ziel, ist, soll, abw, tempo, tempo4, fc, fc4, _
                               Div(fc, ziel), Div(fc4, ziel), bedarf, Num(inp("MAJOFFEN")(ma)), Empty)
        ' Monatsverlauf (kumuliert)
        kum = 0
        For mo = 1 To 12
            m0 = DateSerial(y, mo, 1)
            mEnde = DateSerial(y, mo + 1, 0)
            kum = kum + Num(inp("MAJISTM")(CStr(k) & "|" & mo))
            If m0 <= S Then ik = kum Else ik = Empty
            fk = Empty: f4 = Empty
            If mEnde >= S Then
                b = MinD(mEnde, bis)
                rest = 0
                If b >= r0 Then rest = AT(r0, b)
                fk = ist + Num(tempo) * rest
                f4 = ist + Num(tempo4) * rest
            End If
            sk = Empty
            If atG > 0 Then
                b = MinD(mEnde, bis)
                If b >= von Then sk = ziel * AT(von, b) / atG Else sk = 0#
            End If
            mon.Add CStr(k) & "|" & (y * 100 + mo), Array(vid, ma, y * 100 + mo, ik, fk, f4, sk)
        Next mo
Naechster:
    Next k
    Set CalcMaJahre = res
End Function

' Feldreihenfolge der Zeilen von tbl_MA_Jahr_Monat
Public Function MaJahrMonatFelder() As Variant
    MaJahrMonatFelder = Array(COL_VERTRAG_ID, COL_MA_ID, COL_PERIODE, COL_IST_KUM, COL_FC_KUM, COL_FC4_KUM, COL_SOLL_KUM)
End Function

' Feldreihenfolge der Zeilen von tbl_MA_Jahr (AMPEL zuletzt)
Public Function MaJahrFelder() As Variant
    MaJahrFelder = Array(COL_VERTRAG_ID, COL_MA_ID, COL_NAME, COL_MA_ART, COL_JAHR, COL_STICHTAG, COL_ZIEL_PT, COL_IST_PT, _
                         COL_SOLL_BIS_PT, COL_ABW_SOLL_PT, COL_RATE_PT_AT, COL_RATE_4W_PT_AT, COL_FC_PT, COL_FC_4W_PT, _
                         COL_QUOTE, COL_QUOTE_4W, COL_BEDARF_PT_AT, COL_OFFEN_PT, COL_AMPEL)
End Function

' Feldreihenfolge der Zeilen von tbl_Jahr_Kennzahl
Public Function JahrFelder() As Variant
    JahrFelder = Array(COL_VERTRAG_ID, COL_JAHR, COL_ZIEL_PT, COL_IST_PT, COL_FC_PT, COL_ABW_PT, COL_QUOTE, COL_REST_PT, _
                       COL_REST_AT, COL_BEDARF_PT_AT, COL_STATUS)
End Function

' Dauer je Durchgang der letzten Berechnung (Name -> Sekunden)
Public Function LastTimings() As Object
    If mTimings Is Nothing Then Set mTimings = NewDict()
    Set LastTimings = mTimings
End Function

Public Function Lap(ByVal nm As String, ByVal t0 As Double) As Double
    If mTimings Is Nothing Then Set mTimings = NewDict()
    mTimings(nm) = mTimings(nm) + (Timer - t0)
    Lap = Timer
End Function

Private Function CalcVertrag(ByVal v As Object, ByVal inp As Object, ByVal D As Date, ByVal ist As Object) As Object
    Dim o As clsRow, vid As String, mvp As Object, mv As Variant, pd As Long, p As Variant, pts As Object, eurs As Object
    Dim istPt As Double, istEur As Double, S As Date, E As Date, hasTime As Boolean, budgetPt As Variant, budgetEur As Variant
    Dim zus As Collection, z As Object, soll As Double, gepflegt As Boolean, von As Date, bis As Date
    Dim ms As Collection, a As Double, n As Long, per As Long, kuend As Long, vorlauf As Double
    Dim periods As Object, keys() As Long, i As Long, j As Long, t As Long, kp As Double, ke As Double, f As Variant

    Set o = NewResult(T_KENNZAHL)
    vid = CStr(v.Item(COL_VERTRAG_ID))
    o.Item(COL_VERTRAG_ID) = vid
    For Each f In Array(COL_PROJEKT_ID, COL_LIEFERANT_ID, COL_VERTRAGSART, COL_STATUS, COL_BEZEICHNUNG)
        o.Item(f) = CStr(v.Item(f))
    Next f
    o.Item(COL_START) = DateOrEmpty(v.Item(COL_START))
    o.Item(COL_ENDE) = DateOrEmpty(v.Item(COL_ENDE))
    budgetPt = NumOrEmpty(v.Item(COL_BUDGET_PT))
    budgetEur = NumOrEmpty(v.Item(COL_BUDGET_EUR))
    o.Item(COL_BUDGET_PT) = budgetPt
    o.Item(COL_BUDGET_EUR) = budgetEur
    o.Item(COL_DATENSTAND) = D
    o.Item(COL_MA_NAMEN) = MaNamen(vid, inp)

    ' Ist bis D
    pd = Periode(D)
    Set pts = Scratch(mPts)
    Set eurs = Scratch(mEurs)
    If inp("MON_V").Exists(vid) Then
        Set mvp = inp("MON_VP")
        For Each p In inp("MON_V")(vid)
            If CLng(p) <= pd Then
                mv = mvp(vid & "|" & p)
                pts(CLng(p)) = mv(0)
                istPt = istPt + mv(0)
                If mv(2) Then
                    eurs(CLng(p)) = mv(1)
                    istEur = istEur + mv(1)
                End If
            End If
        Next p
    End If
    o.Item(COL_IST_PT) = istPt
    o.Item(COL_IST_EUR) = istEur
    o.Item(COL_VERBRAUCH_PT_PCT) = Div(istPt, budgetPt)
    o.Item(COL_VERBRAUCH_EUR_PCT) = Div(istEur, budgetEur)
    If Not IsEmpty(budgetPt) Then o.Item(COL_REST_PT) = budgetPt - istPt Else o.Item(COL_REST_PT) = Empty
    If Not IsEmpty(budgetEur) Then o.Item(COL_REST_EUR) = budgetEur - istEur Else o.Item(COL_REST_EUR) = Empty

    Set periods = Scratch(mPeriods)
    For Each p In pts.Keys
        periods(CLng(p)) = True
    Next p

    hasTime = (VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate)
    If Not hasTime Then
        For Each f In Array(COL_ENTSCHEIDUNG_BIS, COL_LAUFZEIT_AT, COL_VERGANGEN_AT, COL_REST_AT, COL_REST_KT, COL_ZEIT_PCT, _
                            COL_SOLL_PT, COL_BURN_INDEX, COL_AVG_PT_MONAT, COL_AVG_EUR_MONAT, COL_RATE_3M, COL_RATE_6M, _
                            COL_RATE_GES, COL_TREND, COL_TREND_STEIGUNG)
            o.Item(f) = Empty
        Next f
    Else
        S = v.Item(COL_START)
        E = v.Item(COL_ENDE)
        If modMaint.IsNumberValue(v.Item(COL_KUEND_FRIST_TAGE)) Then kuend = CLng(v.Item(COL_KUEND_FRIST_TAGE))
        If modMaint.IsNumberValue(v.Item(COL_BESCHAFF_VORLAUF_TAGE)) Then
            vorlauf = CDbl(v.Item(COL_BESCHAFF_VORLAUF_TAGE))
        Else
            vorlauf = inp("CFG")("VORLAUF")
        End If
        o.Item(COL_ENTSCHEIDUNG_BIS) = CDate(E - kuend - vorlauf)
        o.Item(COL_LAUFZEIT_AT) = AT(S, E)
        o.Item(COL_VERGANGEN_AT) = AT(S, MinD(D, E))
        o.Item(COL_REST_AT) = AT(MaxD(D + 1, S), E)
        o.Item(COL_REST_KT) = CLng(E - D)
        o.Item(COL_ZEIT_PCT) = Div(o.Item(COL_VERGANGEN_AT), o.Item(COL_LAUFZEIT_AT))

        ' Soll: Auslastung x Arbeitstage, sonst Budget x Zeitfortschritt
        If inp("ZU_V").Exists(vid) Then
            For Each z In inp("ZU_V")(vid)
                If Not IsFalse(z.Item(COL_AKTIV)) And modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) Then
                    gepflegt = True
                    von = S
                    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then von = MaxD(S, z.Item(COL_GUELTIG_AB))
                    bis = MinD(D, E)
                    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then bis = MinD(bis, z.Item(COL_GUELTIG_BIS))
                    soll = soll + CDbl(z.Item(COL_AUSLASTUNG_PCT)) * AT(von, bis)
                End If
            Next z
        End If
        If gepflegt Then
            o.Item(COL_SOLL_PT) = soll
        ElseIf Not IsEmpty(budgetPt) And Not IsEmpty(o.Item(COL_ZEIT_PCT)) Then
            o.Item(COL_SOLL_PT) = budgetPt * o.Item(COL_ZEIT_PCT)
        Else
            o.Item(COL_SOLL_PT) = Empty
        End If
        o.Item(COL_BURN_INDEX) = Empty
        If Not IsEmpty(o.Item(COL_ZEIT_PCT)) Then
            If o.Item(COL_ZEIT_PCT) >= inp("CFG")("BURN_MIN") Then o.Item(COL_BURN_INDEX) = Div(o.Item(COL_VERBRAUCH_PT_PCT), o.Item(COL_ZEIT_PCT))
        End If

        ' abgeschlossene Monate mit Arbeitstagen (Laufzeit, bis D)
        Set ms = New Collection
        per = Periode(S)
        Do While per <= pd And per <= Periode(E)
            a = AT(MaxD(S, PerStart(per)), MinD(MinD(E, PerEnd(per)), D))
            If a > 0 Then ms.Add Array(per, a)
            per = NextPer(per)
        Loop
        n = ms.Count
        If n > 0 Then
            o.Item(COL_RATE_GES) = PeriodRate(ms, 1, n, pts, inp("SAISON"))
            If n >= 6 Then o.Item(COL_RATE_6M) = PeriodRate(ms, n - 5, n, pts, inp("SAISON")) Else o.Item(COL_RATE_6M) = o.Item(COL_RATE_GES)
            If n >= 3 Then o.Item(COL_RATE_3M) = PeriodRate(ms, n - 2, n, pts, inp("SAISON")) Else o.Item(COL_RATE_3M) = o.Item(COL_RATE_GES)
            o.Item(COL_AVG_PT_MONAT) = SumOver(ms, 1, n, pts) / n
            o.Item(COL_AVG_EUR_MONAT) = SumOver(ms, 1, n, eurs) / n
        Else
            For Each f In Array(COL_RATE_GES, COL_RATE_6M, COL_RATE_3M, COL_AVG_PT_MONAT, COL_AVG_EUR_MONAT)
                o.Item(f) = Empty
            Next f
        End If
        SetTrend o, ms, pts, inp("CFG")("TREND")
        Set o.Item("_MS") = ms

        per = Periode(S)
        Do While per <= pd
            periods(per) = True
            per = NextPer(per)
        Loop
    End If

    ' Ist-Monatsreihe (sortiert, kumuliert)
    If periods.Count > 0 Then
        ReDim keys(1 To periods.Count)
        i = 0
        For Each p In periods.Keys
            i = i + 1
            keys(i) = CLng(p)
        Next p
        For i = 2 To UBound(keys)
            t = keys(i)
            j = i - 1
            Do While j >= 1
                If keys(j) <= t Then Exit Do
                keys(j + 1) = keys(j)
                j = j - 1
            Loop
            keys(j + 1) = t
        Next i
        For i = 1 To UBound(keys)
            ' Zeile als Array in der Reihenfolge von MonatFelder() (CreateObject je Zeile waere teuer)
            kp = kp + Num(pts(keys(i)))
            ke = ke + Num(eurs(keys(i)))
            ist.Add vid & "|" & keys(i), Array(vid, keys(i), "IST", Num(pts(keys(i))), Num(eurs(keys(i))), kp, ke, _
                                              budgetPt, budgetEur)
        Next i
    End If
    Set CalcVertrag = o
End Function

' Summe PT / Summe (AT x Saisonfaktor) ueber ms(i1..i2); leer bei Nenner 0
Private Function PeriodRate(ByVal ms As Collection, ByVal i1 As Long, ByVal i2 As Long, ByVal pts As Object, _
                      ByVal saison As Object) As Variant
    Dim i As Long, sumPt As Double, sumAt As Double, m As Variant, fak As Double
    For i = i1 To i2
        m = ms(i)
        fak = 1
        If saison.Exists(CLng(m(0) Mod 100)) Then fak = saison(CLng(m(0) Mod 100))
        sumAt = sumAt + m(1) * fak
        sumPt = sumPt + Num(pts(CLng(m(0))))
    Next i
    If sumAt <> 0 Then PeriodRate = sumPt / sumAt Else PeriodRate = Empty
End Function

Private Function SumOver(ByVal ms As Collection, ByVal i1 As Long, ByVal i2 As Long, ByVal vals As Object) As Double
    Dim i As Long, m As Variant
    For i = i1 To i2
        m = ms(i)
        If vals.Exists(CLng(m(0))) Then SumOver = SumOver + vals(CLng(m(0)))
    Next i
End Function

' Trend ueber die Monatsraten PT/AT der letzten bis zu 6 abgeschlossenen Monate (mind. 3)
Private Sub SetTrend(ByVal o As Object, ByVal ms As Collection, ByVal pts As Object, ByVal schwelle As Double)
    Dim k As Long, i As Long, y() As Double, mx As Double, my As Double, sxy As Double, sxx As Double
    Dim slope As Double, rel As Double, m As Variant, first As Long
    o.Item(COL_TREND) = Empty
    o.Item(COL_TREND_STEIGUNG) = Empty
    k = ms.Count
    If k > 6 Then k = 6
    If k < 3 Then Exit Sub
    first = ms.Count - k + 1
    ReDim y(0 To k - 1)
    For i = 0 To k - 1
        m = ms(first + i)
        y(i) = Num(pts(CLng(m(0)))) / m(1)
        my = my + y(i)
    Next i
    my = my / k
    mx = (k - 1) / 2
    For i = 0 To k - 1
        sxy = sxy + (i - mx) * (y(i) - my)
        sxx = sxx + (i - mx) ^ 2
    Next i
    slope = sxy / sxx
    If my = 0 Then
        o.Item(COL_TREND) = "STABIL"
        Exit Sub
    End If
    rel = slope / my
    o.Item(COL_TREND_STEIGUNG) = rel
    If rel > schwelle Then
        o.Item(COL_TREND) = "STEIGEND"
    ElseIf rel < -schwelle Then
        o.Item(COL_TREND) = "FALLEND"
    Else
        o.Item(COL_TREND) = "STABIL"
    End If
End Sub

' Namen der aktiv zugeordneten Mitarbeiter, sortiert, mit "; " getrennt
Private Function MaNamen(ByVal vid As String, ByVal inp As Object) As String
    Dim z As Object, c As Collection, nm As String, i As Long, placed As Boolean, s As String, x As Variant, m As Object
    If Not inp("ZU_V").Exists(vid) Then Exit Function
    Set c = New Collection
    For Each z In inp("ZU_V")(vid)
        If Not IsFalse(z.Item(COL_AKTIV)) And inp("MA").Exists(CStr(z.Item(COL_MA_ID))) Then
            Set m = inp("MA")(CStr(z.Item(COL_MA_ID)))
            nm = CStr(m.Item(COL_NACHNAME)) & ", " & CStr(m.Item(COL_VORNAME))
            placed = False
            For i = 1 To c.Count
                If StrComp(nm, CStr(c(i)), vbBinaryCompare) < 0 Then
                    c.Add nm, Before:=i
                    placed = True
                    Exit For
                End If
            Next i
            If Not placed Then c.Add nm
        End If
    Next z
    For Each x In c
        s = s & IIf(Len(s) > 0, "; ", "") & x
    Next x
    MaNamen = s
End Function

'------------------------------------------------------------------------------
' Mitarbeiter und Projekte
'------------------------------------------------------------------------------

' maMon: wird mit Ist-/Soll-Stunden der letzten 12 Monate gefuellt ("MA_ID|PERIODE" -> Array, MaMonatFelder)
Private Function CalcMitarbeiter(ByVal inp As Object, ByVal D As Date, ByVal vRes As Object, ByVal maMon As Object) As Object
    Dim res As Object, mas As Object, z As Object, ids As Object, vid As String, rec As Object, pd As Long, p3 As Long
    Dim fcMa As Object, fcA As Variant
    Dim ma As Variant, o As clsRow, v As Object, anz As Object, soll As Double, mitSoll As Object, wVon As Date
    Dim von As Date, bis As Date, istPt As Double, istEur As Double, pt3 As Double, per As Long, m As Object

    Set res = NewDict()
    Set ids = inp("IDS")
    pd = Periode(D)
    p3 = PrevPer(PrevPer(pd))
    wVon = PerStart(p3)

    ' Mitarbeiter mit aktiver Zuordnung oder Ist auf berechneten Vertraegen (Reihenfolge des Auftretens)
    Set mas = NewDict()
    For Each z In inp("ZU")
        vid = CStr(z.Item(COL_VERTRAG_ID))
        If Not IsFalse(z.Item(COL_AKTIV)) And ids.Exists(vid) Then
            If Not mas.Exists(CStr(z.Item(COL_MA_ID))) Then mas.Add CStr(z.Item(COL_MA_ID)), New Collection
            mas(CStr(z.Item(COL_MA_ID))).Add z
        End If
    Next z
    For Each ma In inp("MON_MA").Keys
        If Not mas.Exists(CStr(ma)) Then
            For Each rec In inp("MON_MA")(ma)
                If CLng(rec.Item(COL_PERIODE)) <= pd Then
                    mas.Add CStr(ma), New Collection
                    Exit For
                End If
            Next rec
        End If
    Next ma

    Set fcMa = ForecastJeMa(inp, D, vRes)

    For Each ma In mas.Keys
        Set anz = Scratch(mAnz)
        Set mitSoll = Scratch(mMitSoll)
        soll = 0
        For Each z In mas(ma)
            Set v = ids(CStr(z.Item(COL_VERTRAG_ID)))
            If VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate Then
                If v.Item(COL_START) <= D And D <= v.Item(COL_ENDE) And ZuAm(z, D) Then anz(CStr(v.Item(COL_VERTRAG_ID))) = True
                If modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) Then
                    von = MaxD(wVon, v.Item(COL_START))
                    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then von = MaxD(von, z.Item(COL_GUELTIG_AB))
                    bis = MinD(D, v.Item(COL_ENDE))
                    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then bis = MinD(bis, z.Item(COL_GUELTIG_BIS))
                    soll = soll + CDbl(z.Item(COL_AUSLASTUNG_PCT)) * AT(von, bis)
                    mitSoll(CStr(v.Item(COL_VERTRAG_ID))) = True
                End If
            End If
        Next z
        istPt = 0
        istEur = 0
        pt3 = 0
        If inp("MON_MA").Exists(CStr(ma)) Then
            For Each rec In inp("MON_MA")(CStr(ma))
                per = CLng(rec.Item(COL_PERIODE))
                If per <= pd Then
                    istPt = istPt + Num(rec.Item(COL_PT))
                    istEur = istEur + Num(rec.Item(COL_EUR))
                    If per >= p3 And mitSoll.Exists(CStr(rec.Item(COL_VERTRAG_ID))) Then pt3 = pt3 + Num(rec.Item(COL_PT))
                End If
            Next rec
        End If
        Set o = NewResult(T_MA_KENNZAHL)
        o.Item(COL_MA_ID) = CStr(ma)
        If inp("MA").Exists(CStr(ma)) Then
            Set m = inp("MA")(CStr(ma))
            o.Item(COL_NAME) = CStr(m.Item(COL_NACHNAME)) & ", " & CStr(m.Item(COL_VORNAME))
            o.Item(COL_MA_ART) = CStr(m.Item(COL_MA_ART))
        Else
            o.Item(COL_NAME) = ", "
            o.Item(COL_MA_ART) = Empty
        End If
        o.Item(COL_DATENSTAND) = D
        o.Item(COL_ANZ_VERTRAEGE_AKTIV) = anz.Count
        o.Item(COL_IST_PT) = istPt
        o.Item(COL_IST_EUR) = istEur
        If soll <> 0 Then o.Item(COL_AUSLASTUNG_PCT) = pt3 / soll Else o.Item(COL_AUSLASTUNG_PCT) = Empty
        fcA = Array(0#, 0#)
        If fcMa.Exists(CStr(ma)) Then fcA = fcMa(CStr(ma))
        o.Item(COL_FC_PT) = istPt + fcA(0)
        o.Item(COL_FC_EUR) = istEur + fcA(1)
        res.Add CStr(ma), o
        MaMonate CStr(ma), mas(ma), inp, D, maMon
    Next ma
    Set CalcMitarbeiter = res
End Function

' Ist- und Soll-Stunden je Monat (12 Monate bis zur Periode von D), Spezifikation reference_calc.ma_monat:
' Ist = Stunden auf berechneten Vertraegen; Soll = Auslastung x Arbeitstage (Monat, Laufzeit, Zuordnung) x Std/PT
Private Sub MaMonate(ByVal ma As String, ByVal zs As Collection, ByVal inp As Object, ByVal D As Date, ByVal maMon As Object)
    Dim pers(0 To 11) As Long, ist(0 To 11) As Double, soll(0 To 11) As Double, i As Long, per As Long
    Dim rec As Object, z As Object, v As Object, von As Date, bis As Date, std As Double, defStd As Double
    pers(11) = Periode(D)
    For i = 10 To 0 Step -1
        pers(i) = PrevPer(pers(i + 1))
    Next i
    If inp("MON_MA").Exists(ma) Then
        For Each rec In inp("MON_MA")(ma)
            per = CLng(rec.Item(COL_PERIODE))
            If per >= pers(0) And per <= pers(11) Then
                For i = 0 To 11
                    If pers(i) = per Then
                        ist(i) = ist(i) + Num(rec.Item(COL_STUNDEN))
                        Exit For
                    End If
                Next i
            End If
        Next rec
    End If
    defStd = 8
    If inp("CFG").Exists("STD") Then defStd = inp("CFG")("STD")
    For Each z In zs
        Set v = inp("IDS")(CStr(z.Item(COL_VERTRAG_ID)))
        If modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) And VarType(v.Item(COL_START)) = vbDate And _
           VarType(v.Item(COL_ENDE)) = vbDate Then
            If modMaint.IsNumberValue(v.Item(COL_STD_JE_PT)) Then std = CDbl(v.Item(COL_STD_JE_PT)) Else std = defStd
            If std = 0 Then std = defStd
            For i = 0 To 11
                von = MaxD(PerStart(pers(i)), v.Item(COL_START))
                If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then von = MaxD(von, z.Item(COL_GUELTIG_AB))
                bis = MinD(PerEnd(pers(i)), v.Item(COL_ENDE))
                If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then bis = MinD(bis, z.Item(COL_GUELTIG_BIS))
                soll(i) = soll(i) + CDbl(z.Item(COL_AUSLASTUNG_PCT)) * AT(von, bis) * std
            Next i
        End If
    Next z
    For i = 0 To 11
        maMon.Add ma & "|" & pers(i), Array(ma, pers(i), D, ist(i), soll(i))
    Next i
End Sub

' Feldreihenfolge der Zeilen von tbl_MA_Monat
Public Function MaMonatFelder() As Variant
    MaMonatFelder = Array(COL_MA_ID, COL_PERIODE, COL_DATENSTAND, COL_IST_STD, COL_SOLL_STD)
End Function

Private Function ZuAm(ByVal z As Object, ByVal D As Date) As Boolean
    ZuAm = True
    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then
        If z.Item(COL_GUELTIG_AB) > D Then ZuAm = False
    End If
    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then
        If z.Item(COL_GUELTIG_BIS) < D Then ZuAm = False
    End If
End Function

Private Function CalcProjekte(ByVal inp As Object, ByVal D As Date, ByVal vRes As Object) As Object
    Dim res As Object, pids As Object, p As Variant, v As Object, o As clsRow, pr As Object, sumB As Double
    Dim sumIst As Double, anz As Long, pid As String, sumFc As Double, sumMk As Double, vo As Object
    Set res = NewDict()
    ' Vertraege je Projekt (Reihenfolge der Vertragstabelle) - einmal gruppiert statt je Projekt alle Vertraege
    Set pids = NewDict()
    For Each p In inp("PROJ").Keys
        pids.Add CStr(p), New Collection
    Next p
    For Each v In inp("V")
        If Len(CStr(v.Item(COL_PROJEKT_ID))) > 0 Then
            If Not pids.Exists(CStr(v.Item(COL_PROJEKT_ID))) Then pids.Add CStr(v.Item(COL_PROJEKT_ID)), New Collection
            pids(CStr(v.Item(COL_PROJEKT_ID))).Add v
        End If
    Next v
    For Each p In SortedKeys(pids)
        pid = CStr(p)
        sumB = 0
        sumIst = 0
        sumFc = 0
        sumMk = 0
        anz = 0
        For Each v In pids(pid)
            Set vo = vRes(CStr(v.Item(COL_VERTRAG_ID)))
            anz = anz + 1
            sumB = sumB + Num(v.Item(COL_BUDGET_EUR))
            sumIst = sumIst + vo.Item(COL_IST_EUR)
            If IsEmpty(vo.Item(COL_FC_EUR_ENDE)) Then sumFc = sumFc + vo.Item(COL_IST_EUR) Else sumFc = sumFc + vo.Item(COL_FC_EUR_ENDE)
            sumMk = sumMk + Num(vo.Item(COL_MEHRKOSTEN_EUR))
        Next v
        Set o = NewResult(T_PROJEKT_KENNZAHL)
        o.Item(COL_PROJEKT_ID) = pid
        If inp("PROJ").Exists(pid) Then
            Set pr = inp("PROJ")(pid)
            o.Item(COL_PROJEKTNAME) = CStr(pr.Item(COL_PROJEKTNAME))
            o.Item(COL_VERANTWORTLICHER) = CStr(pr.Item(COL_VERANTWORTLICHER))
            o.Item(COL_BUDGET_EUR) = NumOrEmpty(pr.Item(COL_BUDGET_EUR))
        Else
            o.Item(COL_PROJEKTNAME) = Empty
            o.Item(COL_VERANTWORTLICHER) = Empty
            o.Item(COL_BUDGET_EUR) = Empty
        End If
        o.Item(COL_DATENSTAND) = D
        o.Item(COL_SUMME_VERTRAGSBUDGET_EUR) = sumB
        o.Item(COL_IST_EUR) = sumIst
        o.Item(COL_ANZ_VERTRAEGE) = anz
        o.Item(COL_FC_EUR) = sumFc
        o.Item(COL_MEHRKOSTEN_EUR) = sumMk
        res.Add pid, o
    Next p
    Set CalcProjekte = res
End Function

Private Function SortedKeys(ByVal d As Object) As Collection
    Dim res As Collection, k As Variant, i As Long, placed As Boolean
    Set res = New Collection
    For Each k In d.Keys
        placed = False
        For i = 1 To res.Count
            If StrComp(CStr(k), CStr(res(i)), vbBinaryCompare) < 0 Then
                res.Add CStr(k), Before:=i
                placed = True
                Exit For
            End If
        Next i
        If Not placed Then res.Add CStr(k)
    Next k
    Set SortedKeys = res
End Function


'------------------------------------------------------------------------------
' Forecast (Kap. 13, Phase 6b)
'------------------------------------------------------------------------------

Private Function FcFelder() As Variant
    FcFelder = Array(COL_ENDE_EFF, COL_RATE_FC, COL_FC_PT_ENDE, COL_FC_EUR_ENDE, COL_FC_PT_MIN, COL_FC_PT_MAX, _
                     COL_FC_ABW_PT, COL_FC_ABW_EUR, COL_FC_ABW_PCT, COL_MEHRKOSTEN_EUR, COL_PT_UEBERSCHREITUNG, _
                     COL_REICHWEITE_DATUM, COL_RESTREICHWEITE_MONATE, COL_FC_METHODE, COL_FC_DELTA_EUR_1M, _
                     COL_FC_DELTA_PCT_1M, COL_FC_DELTA_EUR_3M, COL_FC_DELTA_PCT_3M)
End Function

' Zuordnung am Tag d gueltig (leeres Ab/Bis = offen)
Private Function ZuDeckt(ByVal z As Object, ByVal d As Date) As Boolean
    ZuDeckt = True
    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then
        If z.Item(COL_GUELTIG_AB) > d Then ZuDeckt = False
    End If
    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then
        If z.Item(COL_GUELTIG_BIS) < d Then ZuDeckt = False
    End If
End Function

' Tagessatz am Tag d: gueltige Kondition (spaetestes Ab), sonst letzte vorher begonnene, sonst die erste; Empty = keine
Public Function SatzAm(ByVal vid As String, ByVal d As Date, ByVal inp As Object) As Variant
    Dim k As Variant, best As Variant, bestAb As Date, found As Boolean, vorAb As Date, vor As Variant, foundVor As Boolean
    Dim firstAb As Date, first As Variant, foundFirst As Boolean
    SatzAm = Empty
    If Not inp("KOND").Exists(vid) Then Exit Function
    For Each k In inp("KOND")(vid)
        If k(0) <= d Then
            If IsEmpty(k(1)) Then
                If Not found Or k(0) > bestAb Then best = k(2): bestAb = k(0): found = True
            ElseIf d <= k(1) Then
                If Not found Or k(0) > bestAb Then best = k(2): bestAb = k(0): found = True
            End If
            If Not foundVor Or k(0) > vorAb Then vor = k(2): vorAb = k(0): foundVor = True
        End If
        If Not foundFirst Or k(0) < firstAb Then first = k(2): firstAb = k(0): foundFirst = True
    Next k
    If found Then
        SatzAm = best
    ElseIf foundVor Then
        SatzAm = vor
    ElseIf foundFirst Then
        SatzAm = first
    End If
End Function

' Erster Tag ab von, an dem die kumulierten Arbeitstage zielAt erreichen
Private Function DatumBei(ByVal von As Date, ByVal zielAt As Double) As Date
    Dim d As Date, cum As Double, i As Long
    d = von
    For i = 1 To 4000
        cum = cum + modCalendar.WorkFactor(d)
        If Weekday(d, vbMonday) <= 5 And cum >= zielAt - 0.000000001 Then
            DatumBei = d
            Exit Function
        End If
        d = d + 1
    Next i
    DatumBei = d
End Function

Private Sub Forecast(ByVal v As Object, ByVal o As Object, ByVal inp As Object, ByVal D As Date, ByVal fcRows As Object)
    Dim f As Variant, vid As String, S As Date, E As Date, istPt As Double, istEur As Double, bpt As Variant, beur As Variant
    Dim ovRate As Variant, ovEndPt As Variant, ovEnde As Variant, hasRate As Boolean, hasEndPt As Boolean
    Dim hasEnde As Boolean, x As Object, ende As Date, z As Object, zEnd As Date, zMax As Date, hasAkt As Boolean, m As Object
    Dim ms As Collection, n As Long, stichtag As Date, sumA As Double, anyA As Boolean, rPlan As Double, r As Double
    Dim rIst As Double, alpha As Double, methode As String, mon As Collection, p As Long, von As Date, a As Double
    Dim fak As Double, sw As Double, mm As Variant, rest As Double, kp As Double, ke As Variant, eurOk As Boolean
    Dim fpt As Double, feur As Variant, row As Object, vals As Collection, rmin As Double, rmax As Double, rr As Variant
    Dim gilt As Boolean, budget As Variant, cum As Double, k As Long, wert As Variant, cand As Variant, best As Variant, monate As Long

    For Each f In FcFelder()
        o.Item(f) = Empty
    Next f
    o.Item(COL_OVERRIDE_AKTIV) = False
    If VarType(v.Item(COL_START)) <> vbDate Or VarType(v.Item(COL_ENDE)) <> vbDate Then Exit Sub
    vid = CStr(v.Item(COL_VERTRAG_ID))
    S = v.Item(COL_START)
    E = v.Item(COL_ENDE)
    istPt = o.Item(COL_IST_PT)
    istEur = o.Item(COL_IST_EUR)
    bpt = o.Item(COL_BUDGET_PT)
    beur = o.Item(COL_BUDGET_EUR)

    ' gueltige Overrides (GUELTIG_BIS leer oder >= D), je Art der letzte
    If inp("OV").Exists(vid) Then
        For Each x In inp("OV")(vid)
            If VarType(x.Item(COL_GUELTIG_BIS)) <> vbDate Then
                gilt = True
            Else
                gilt = (x.Item(COL_GUELTIG_BIS) >= D)
            End If
            If gilt Then
                wert = modFcOverride.NormWert(CStr(x.Item(COL_ART)), x.Item(COL_WERT))
                Select Case UCase$(CStr(x.Item(COL_ART)))
                    Case "RATE": ovRate = wert: hasRate = True
                    Case "END_PT": ovEndPt = wert: hasEndPt = True
                    Case "ENDE_EINSATZ": ovEnde = wert: hasEnde = True
                End Select
            End If
        Next x
    End If

    ' effektives Leistungsende
    ende = E
    If hasEnde Then
        If VarType(ovEnde) = vbDate Then ende = MinD(ende, ovEnde)
    End If
    If inp("ZU_V").Exists(vid) Then
        For Each z In inp("ZU_V")(vid)
            If Not IsFalse(z.Item(COL_AKTIV)) Then
                zEnd = E
                If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then zEnd = z.Item(COL_GUELTIG_BIS)
                If inp("MA").Exists(CStr(z.Item(COL_MA_ID))) Then
                    Set m = inp("MA")(CStr(z.Item(COL_MA_ID)))
                    If m.Exists(COL_AUSTRITT) Then
                        If VarType(m.Item(COL_AUSTRITT)) = vbDate Then zEnd = MinD(zEnd, m.Item(COL_AUSTRITT))
                    End If
                End If
                If Not hasAkt Or zEnd > zMax Then zMax = zEnd
                hasAkt = True
            End If
        Next z
    End If
    If hasAkt Then ende = MinD(ende, zMax)
    o.Item(COL_ENDE_EFF) = ende

    If E <= D Then
        o.Item(COL_FC_METHODE) = "IST"
        o.Item(COL_FC_PT_ENDE) = istPt
        o.Item(COL_FC_EUR_ENDE) = istEur
        o.Item(COL_FC_PT_MIN) = istPt
        o.Item(COL_FC_PT_MAX) = istPt
    Else
        Set ms = o.Item("_MS")
        n = ms.Count
        stichtag = MaxD(D + 1, S)
        If inp("ZU_V").Exists(vid) Then
            For Each z In inp("ZU_V")(vid)
                If Not IsFalse(z.Item(COL_AKTIV)) And modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) Then
                    If ZuDeckt(z, stichtag) Then
                        sumA = sumA + CDbl(z.Item(COL_AUSLASTUNG_PCT))
                        anyA = True
                    End If
                End If
            Next z
        End If
        If anyA Then
            rPlan = sumA
        ElseIf Not IsEmpty(bpt) And Num(o.Item(COL_LAUFZEIT_AT)) <> 0 Then
            rPlan = bpt / o.Item(COL_LAUFZEIT_AT)
        End If
        If S > D Or n = 0 Then
            r = rPlan
            methode = "PLAN"
        Else
            rIst = inp("CFG")("W3") * o.Item(COL_RATE_3M) + inp("CFG")("W6") * o.Item(COL_RATE_6M) + inp("CFG")("WG") * o.Item(COL_RATE_GES)
            alpha = n / inp("CFG")("FC_MIN")
            If alpha > 1 Then alpha = 1
            r = alpha * rIst + (1 - alpha) * rPlan
            methode = "GEWICHTET"
        End If
        If hasRate Then
            If modMaint.IsNumberValue(ovRate) Then
                r = CDbl(ovRate)
                methode = "OVERRIDE_RATE"
            End If
        End If

        ' Restmonate: Array(Periode, AT_rest, Gewicht AT*S, Satz, erster gezaehlter Tag)
        Set mon = New Collection
        If ende > D Then
            p = Periode(D + 1)
            Do While p <= Periode(ende)
                von = MaxD(MaxD(D + 1, S), PerStart(p))
                a = AT(von, MinD(ende, PerEnd(p)))
                If a > 0 Then
                    fak = 1
                    If inp("SAISON").Exists(CLng(p Mod 100)) Then fak = inp("SAISON")(CLng(p Mod 100))
                    mon.Add Array(p, a, a * fak, SatzAm(vid, von, inp), von)
                    sw = sw + a * fak
                End If
                p = NextPer(p)
            Loop
        End If
        If hasEndPt And mon.Count > 0 And sw > 0 Then
            If modMaint.IsNumberValue(ovEndPt) Then
                rest = CDbl(ovEndPt) - istPt
                If rest < 0 Then rest = 0
                r = rest / sw
                methode = "OVERRIDE_PT"
            End If
        End If
        o.Item(COL_FC_METHODE) = methode
        o.Item(COL_OVERRIDE_AKTIV) = (Left$(methode, 8) = "OVERRIDE")
        If hasEnde Then
            If VarType(ovEnde) = vbDate Then
                If ovEnde < E Then o.Item(COL_OVERRIDE_AKTIV) = True
            End If
        End If
        o.Item(COL_RATE_FC) = r

        ' Monatswerte
        kp = istPt
        ke = istEur
        eurOk = True
        Set vals = New Collection
        For Each mm In mon
            fpt = r * mm(2)
            If IsEmpty(mm(3)) Then feur = Empty Else feur = fpt * mm(3)
            kp = kp + fpt
            If IsEmpty(feur) Then eurOk = False
            If IsEmpty(ke) Or IsEmpty(feur) Then ke = Empty Else ke = ke + feur
            fcRows.Add vid & "|" & mm(0), Array(vid, mm(0), "FC", fpt, feur, kp, ke, bpt, beur)
            vals.Add Array(fpt, feur)
        Next mm
        o.Item(COL_FC_PT_ENDE) = kp
        If eurOk Then o.Item(COL_FC_EUR_ENDE) = ke Else o.Item(COL_FC_EUR_ENDE) = Empty

        ' Korridor
        If methode = "OVERRIDE_PT" Or mon.Count = 0 Then
            o.Item(COL_FC_PT_MIN) = kp
            o.Item(COL_FC_PT_MAX) = kp
        Else
            rmin = r
            rmax = r
            If n > 0 And S <= D Then
                For Each rr In Array(o.Item(COL_RATE_3M), o.Item(COL_RATE_6M), o.Item(COL_RATE_GES))
                    If rr < rmin Then rmin = rr
                    If rr > rmax Then rmax = rr
                Next rr
            End If
            o.Item(COL_FC_PT_MIN) = istPt + rmin * sw
            o.Item(COL_FC_PT_MAX) = istPt + rmax * sw
        End If

        ' Reichweite (PT und EUR, das fruehere Datum)
        best = Empty
        For k = 0 To 1
            If k = 0 Then budget = bpt Else budget = beur
            If Not IsEmpty(budget) Then
                cand = Empty
                If k = 0 Then cum = istPt Else cum = istEur
                If cum > budget Then
                    cand = D
                Else
                    For p = 1 To mon.Count
                        wert = vals(p)(k)
                        If IsEmpty(wert) Then Exit For
                        If wert > 0 And cum + wert > budget Then
                            cand = DatumBei(mon(p)(4), (budget - cum) / wert * mon(p)(1))
                            Exit For
                        End If
                        cum = cum + wert
                    Next p
                End If
                If Not IsEmpty(cand) Then
                    If IsEmpty(best) Then
                        best = cand
                    ElseIf cand < best Then
                        best = cand
                    End If
                End If
            End If
        Next k
        o.Item(COL_REICHWEITE_DATUM) = best

        If r <> 0 And Not IsEmpty(o.Item(COL_REST_PT)) And Num(o.Item(COL_LAUFZEIT_AT)) <> 0 Then
            monate = (Year(E) - Year(S)) * 12 + Month(E) - Month(S) + 1
            If o.Item(COL_REST_PT) > 0 Then rest = o.Item(COL_REST_PT) Else rest = 0
            o.Item(COL_RESTREICHWEITE_MONATE) = rest / (r * o.Item(COL_LAUFZEIT_AT) / monate)
        End If
    End If

    ' Abweichungen
    If Not IsEmpty(bpt) Then
        o.Item(COL_FC_ABW_PT) = o.Item(COL_FC_PT_ENDE) - bpt
        If o.Item(COL_FC_ABW_PT) > 0 Then o.Item(COL_PT_UEBERSCHREITUNG) = o.Item(COL_FC_ABW_PT) Else o.Item(COL_PT_UEBERSCHREITUNG) = 0#
    End If
    If Not IsEmpty(beur) And Not IsEmpty(o.Item(COL_FC_EUR_ENDE)) Then
        o.Item(COL_FC_ABW_EUR) = o.Item(COL_FC_EUR_ENDE) - beur
        o.Item(COL_FC_ABW_PCT) = Div(o.Item(COL_FC_ABW_EUR), beur)
        If o.Item(COL_FC_ABW_EUR) > 0 Then o.Item(COL_MEHRKOSTEN_EUR) = o.Item(COL_FC_ABW_EUR) Else o.Item(COL_MEHRKOSTEN_EUR) = 0#
    End If
End Sub

' Veraenderung FC_EUR_ENDE gegenueber dem letzten Snapshot vor D (1M) und dem Snapshot <= Monatsende 3 Monate vor D (3M)
Private Sub Budgettrend(ByVal vid As String, ByVal o As Object, ByVal inp As Object, ByVal D As Date)
    Dim x As Variant, ref3 As Date, d1 As Variant, v1 As Double, d3 As Variant, v3 As Double
    If IsEmpty(o.Item(COL_FC_EUR_ENDE)) Then Exit Sub
    If Not inp("SNAP").Exists(vid) Then Exit Sub
    ref3 = PerEnd(PrevPer(PrevPer(PrevPer(Periode(D)))))
    For Each x In inp("SNAP")(vid)
        If x(0) < D Then
            If IsEmpty(d1) Then
                d1 = x(0): v1 = x(1)
            ElseIf x(0) > d1 Then
                d1 = x(0): v1 = x(1)
            End If
            If x(0) <= ref3 Then
                If IsEmpty(d3) Then
                    d3 = x(0): v3 = x(1)
                ElseIf x(0) > d3 Then
                    d3 = x(0): v3 = x(1)
                End If
            End If
        End If
    Next x
    If Not IsEmpty(d1) Then
        o.Item(COL_FC_DELTA_EUR_1M) = o.Item(COL_FC_EUR_ENDE) - v1
        o.Item(COL_FC_DELTA_PCT_1M) = Div(o.Item(COL_FC_DELTA_EUR_1M), v1)
    End If
    If Not IsEmpty(d3) Then
        o.Item(COL_FC_DELTA_EUR_3M) = o.Item(COL_FC_EUR_ENDE) - v3
        o.Item(COL_FC_DELTA_PCT_3M) = Div(o.Item(COL_FC_DELTA_EUR_3M), v3)
    End If
End Sub

' Rest-Forecast je Vertrag auf die am Stichtag aktiven Zuordnungen verteilen: MA_ID -> Array(PT, EUR)
Private Function ForecastJeMa(ByVal inp As Object, ByVal D As Date, ByVal vRes As Object) As Object
    Dim res As Object, v As Object, o As Object, vid As String, rpt As Double, reur As Double, st As Date
    Dim zs As Collection, z As Object, allA As Boolean, sumW As Double, w As Double, a As Variant, useA As Boolean
    Set res = NewDict()
    For Each v In inp("V")
        vid = CStr(v.Item(COL_VERTRAG_ID))
        Set o = vRes(vid)
        If VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate And Not IsEmpty(o.Item(COL_FC_PT_ENDE)) Then
            rpt = o.Item(COL_FC_PT_ENDE) - o.Item(COL_IST_PT)
            If IsEmpty(o.Item(COL_FC_EUR_ENDE)) Then reur = 0 Else reur = o.Item(COL_FC_EUR_ENDE) - o.Item(COL_IST_EUR)
            st = MaxD(D + 1, v.Item(COL_START))
            Set zs = New Collection
            allA = True
            sumW = 0
            If inp("ZU_V").Exists(vid) Then
                For Each z In inp("ZU_V")(vid)
                    If Not IsFalse(z.Item(COL_AKTIV)) And ZuDeckt(z, st) Then
                        zs.Add z
                        If modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) Then
                            sumW = sumW + CDbl(z.Item(COL_AUSLASTUNG_PCT))
                        Else
                            allA = False
                        End If
                    End If
                Next z
            End If
            If zs.Count > 0 Then
                ' Anteil nach Auslastung, wenn bei allen gepflegt (Summe > 0), sonst gleich
                useA = (allA And sumW > 0)
                If Not useA Then sumW = zs.Count
                For Each z In zs
                    If useA Then w = CDbl(z.Item(COL_AUSLASTUNG_PCT)) Else w = 1
                    If res.Exists(CStr(z.Item(COL_MA_ID))) Then a = res(CStr(z.Item(COL_MA_ID))) Else a = Array(0#, 0#)
                    a(0) = a(0) + rpt * w / sumW
                    a(1) = a(1) + reur * w / sumW
                    res(CStr(z.Item(COL_MA_ID))) = a
                Next z
            End If
        End If
    Next v
    Set ForecastJeMa = res
End Function

Private Function MergeDicts(ByVal a As Object, ByVal b As Object) As Object
    Dim res As Object, k As Variant
    Set res = NewDict()
    For Each k In a.Keys
        res.Add k, a(k)
    Next k
    For Each k In b.Keys
        If Not res.Exists(k) Then res.Add k, b(k)
    Next k
    Set MergeDicts = res
End Function

' Vorschau einer Forecast-Anpassung: rechnet mit der zusaetzlichen Anpassung, ohne etwas zu schreiben.
' Liefert die Kennzahlen des Vertrags (Nothing, wenn der Vertrag nicht berechnet wird).
Public Function PreviewOverride(ByVal vid As String, ByVal rec As Object) As Object
    Dim inp As Object, D As Date, res As Object
    modConfig.Reload
    D = CurrentDatenstand()
    Set inp = LoadInputs()
    If Not inp("OV").Exists(vid) Then inp("OV").Add vid, New Collection
    inp("OV")(vid).Add rec
    Set res = CalcAll(inp, D)
    If res("VERTRAG").Exists(vid) Then Set PreviewOverride = res("VERTRAG")(vid)
End Function

'------------------------------------------------------------------------------
' Neuberechnung und Schreiben
'------------------------------------------------------------------------------

' Berechnet alles neu und schreibt tbl_Kennzahl, tbl_Forecast_Monat, tbl_MA_Kennzahl, tbl_Projekt_Kennzahl.
Public Function Recalculate() As String
    Dim D As Date, inp As Object, res As Object, t0 As Double, nr As Long, ds As String, det As Object
    If Not modSperre.Setzen(modText.T("SP_V_RECHNEN")) Then
        Recalculate = ""        ' Setzen hat die Meldung schon gezeigt
        Exit Function
    End If
    On Error GoTo EH
    t0 = Timer
    modConfig.Reload    ' Aenderungen in S_Config ohne Neustart wirksam
    modApp.BeginBulk modText.T("CALC_LAEUFT")
    modCalendar.Reset
    D = CurrentDatenstand()
    Set inp = LoadInputs()
    Set res = CalcAll(inp, D)
    ' Ampeln (Kap. 14) ergaenzen die Ergebnisse, bevor geschrieben wird
    Set det = modAmpel.Apply(inp, res, D, modAmpel.LoadSchwellen(), modConfig.GetBool("INTERN_PERSONENBEZUG", True))
    WriteAll res, det, D
    modApp.EndBulk
    modSperre.Loesen
    modLog.LogInfo "modCalc", "Recalculate", "Datenstand " & Format$(D, "yyyy-mm-dd") & ", " & res("VERTRAG").Count & _
                   " Vertraege, " & Format$(Timer - t0, "0.0") & " s"
    Recalculate = modText.T("CALC_FERTIG", modUI.FormatUserDate(D), CStr(res("VERTRAG").Count), _
                            CStr(res("MA").Count), Format$(Timer - t0, "0.0"))
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modApp.EndBulk True
    modSperre.Loesen
    Err.Raise nr, "modCalc.Recalculate", ds
End Function

' Schreibt alle Ergebnistabellen und aktualisiert die Auswertungslisten (auch fuer Tests mit eigenen Eingaben)
Public Sub WriteAll(ByVal res As Object, ByVal det As Object, ByVal D As Date)
    WriteResult T_KENNZAHL, res("VERTRAG"), COL_VERTRAG_ID
    WriteRows T_AMPEL_DETAIL, det, modAmpel.DetailFelder()
    WriteRows T_FORECAST_MONAT, MergeDicts(res("IST"), res("FC")), MonatFelder()
    WriteSnapshot D, res("VERTRAG")
    WriteResult T_MA_KENNZAHL, res("MA"), COL_MA_ID
    WriteRows T_MA_MONAT, res("MA_MONAT"), MaMonatFelder()
    If res.Exists("JAHR") Then WriteRows T_JAHR_KENNZAHL, res("JAHR"), JahrFelder()
    If res.Exists("MA_JAHR") Then WriteRows T_MA_JAHR, res("MA_JAHR"), MaJahrFelder()
    If res.Exists("MA_JAHR_MONAT") Then WriteRows T_MA_JAHR_MONAT, res("MA_JAHR_MONAT"), MaJahrMonatFelder()
    WriteResult T_PROJEKT_KENNZAHL, res("PROJEKT"), COL_PROJEKT_ID
    ' Auswertungslisten (L_Vertraege, L_Risiken, L_Auslauf) zeigen den neuen Stand; Dashboards rechnen per Formel
    modListen.RefreshAuswertungen
End Sub

' Feldreihenfolge der Monatszeilen (Arrays) fuer tbl_Forecast_Monat
Public Function MonatFelder() As Variant
    MonatFelder = Array(COL_VERTRAG_ID, COL_PERIODE, COL_TYP, COL_PT, COL_EUR, COL_KUM_PT, COL_KUM_EUR, COL_BUDGET_PT, _
                        COL_BUDGET_EUR)
End Function

' Wert eines Feldes aus einer Array-Zeile (Tests, Auswertungen)
Public Function FieldValue(ByVal row As Variant, ByVal fields As Variant, ByVal nm As String) As Variant
    Dim i As Long
    For i = LBound(fields) To UBound(fields)
        If fields(i) = nm Then
            FieldValue = row(i - LBound(fields))
            Exit Function
        End If
    Next i
End Function

' Ersetzt den Tabelleninhalt durch Array-Zeilen; fields = Spaltennamen in Zeilenreihenfolge
Private Sub WriteRows(ByVal tableName As String, ByVal rows As Object, ByVal fields As Variant)
    Dim tb As clsTable, k As Variant, row As Variant, r As Long, j As Long, cols() As Long
    Set tb = New clsTable
    tb.Init tableName
    tb.Load True
    ReDim cols(LBound(fields) To UBound(fields))
    For j = LBound(fields) To UBound(fields)
        If tb.HasColumn(CStr(fields(j))) Then cols(j) = tb.ColIndex(CStr(fields(j)))
    Next j
    For Each k In rows.Keys
        row = rows(k)
        r = tb.AddRow
        For j = LBound(fields) To UBound(fields)
            If cols(j) > 0 Then tb.SetValueAt r, cols(j), row(j - LBound(fields))
        Next j
    Next k
    tb.Flush
End Sub

' Ersetzt den Tabelleninhalt; keyCol = Spalte, die den Schluessel des Dictionaries aufnimmt ("" = in den Feldern).
' Alle Zeilen haben dieselben Felder (clsRow mit gemeinsamem Index) - Spaltenpositionen einmal ermitteln.
Private Sub WriteResult(ByVal tableName As String, ByVal rows As Object, ByVal keyCol As String)
    Dim tb As clsTable, k As Variant, o As Object, r As Long, fields As Variant, cols() As Long, j As Long
    Set tb = New clsTable
    tb.Init tableName
    tb.Load True
    For Each k In rows.Keys
        Set o = rows(k)
        If IsEmpty(fields) Then
            fields = o.Keys
            ReDim cols(LBound(fields) To UBound(fields))
            For j = LBound(fields) To UBound(fields)
                If tb.HasColumn(CStr(fields(j))) And StrComp(CStr(fields(j)), keyCol, vbTextCompare) <> 0 Then
                    cols(j) = tb.ColIndex(CStr(fields(j)))
                End If
            Next j
        End If
        r = tb.AddRow
        If Len(keyCol) > 0 Then tb.SetValue r, keyCol, CStr(k)
        For j = LBound(fields) To UBound(fields)
            If cols(j) > 0 Then tb.SetValueAt r, cols(j), o.Item(fields(j))
        Next j
    Next k
    tb.Flush
End Sub

' Snapshot je Datenstand: vorhandene Zeilen desselben Datenstands werden ersetzt (Budgettrend, Prognoseverlauf)
Private Sub WriteSnapshot(ByVal D As Date, ByVal vRes As Object)
    Dim tb As clsTable, r As Long, k As Variant, o As Object, impId As String, f As Variant
    impId = LatestCatsImportId()
    Set tb = New clsTable
    tb.Init T_SNAPSHOT
    tb.Load
    For r = tb.RowCount To 1 Step -1
        If VarType(tb.Value(r, COL_DATENSTAND)) = vbDate Then
            If tb.Value(r, COL_DATENSTAND) = D Then tb.DeleteRow r
        End If
    Next r
    For Each k In vRes.Keys
        Set o = vRes(k)
        r = tb.AddRow
        tb.SetValue r, COL_DATENSTAND, D
        tb.SetValue r, COL_VERTRAG_ID, CStr(k)
        For Each f In Array(COL_IST_PT, COL_IST_EUR, COL_FC_PT_ENDE, COL_FC_EUR_ENDE, COL_BUDGET_PT, COL_BUDGET_EUR, COL_RATE_FC, _
                            COL_AMPEL)
            tb.SetValue r, CStr(f), o.Item(f)
        Next f
        tb.SetValue r, COL_IMPORT_ID, impId
    Next k
    tb.Flush
End Sub

Private Function LatestCatsImportId() As String
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    For r = tb.RowCount To 1 Step -1
        If CStr(tb.Value(r, COL_IMPORT_TYP)) = modImportCATS.IMPORT_TYP Then
            LatestCatsImportId = CStr(tb.Value(r, COL_IMPORT_ID))
            Exit Function
        End If
    Next r
End Function
