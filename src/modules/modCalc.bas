Attribute VB_Name = "modCalc"
'==============================================================================
' modCalc - Kennzahlen je Vertrag, Mitarbeiter und Projekt (docs Kap. 13/15), Phase 6a: Ist-Basis
' Spezifikation und Erwartungswerte: tools/reference_calc.py
'
'   msg = Recalculate()                       ' Datenstand ermitteln, rechnen, Ergebnistabellen schreiben
'   Set inp = BuildInputs(...)                ' Eingaben aus Datensaetzen (testbar ohne Tabellen)
'   Set res = CalcAll(inp, D)                 ' -> Dictionary VERTRAG / IST / MA / PROJEKT
'
' Ergebnisse sind Dictionaries Feldname -> Wert; leere Kennzahlen (z. B. Division durch 0) sind Empty.
'==============================================================================
Option Explicit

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

Private Function RecordsOf(ByVal tableName As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    For r = 1 To tb.RowCount
        res.Add modMaint.RecordFromRow(tb, r)
    Next r
    Set RecordsOf = res
End Function

Public Function LoadInputs() As Object
    Dim saison As Object, rec As Object, cfg As Object
    Set saison = NewDict()
    If modConfig.GetBool("FC_SAISON_AKTIV", False) Then
        For Each rec In RecordsOf(T_SAISON)
            If modMaint.IsNumberValue(rec(COL_MONAT)) And modMaint.IsNumberValue(rec(COL_FAKTOR_AKTIV)) Then
                saison(CLng(rec(COL_MONAT))) = CDbl(rec(COL_FAKTOR_AKTIV))
            End If
        Next rec
    End If
    Set cfg = NewDict()
    cfg("VORLAUF") = modConfig.GetNum("BESCHAFF_VORLAUF_TAGE", 42)
    cfg("BURN_MIN") = modConfig.GetNum("BURN_MIN_ZEIT_PCT", 0.1)
    cfg("TREND") = modConfig.GetNum("TREND_SCHWELLE", 0.05)
    Set LoadInputs = BuildInputs(RecordsOf(T_VERTRAG), RecordsOf(T_ZUORDNUNG), RecordsOf(T_MITARBEITER), _
                                 RecordsOf(T_PROJEKT), RecordsOf(T_CATS_MONAT), saison, cfg)
End Function

' Nachschlagetabellen. saison: Kalendermonat -> Faktor (leer = Saison aus); cfg: VORLAUF, BURN_MIN, TREND.
Public Function BuildInputs(ByVal vertraege As Collection, ByVal zuordnungen As Collection, _
                            ByVal mitarbeiter As Collection, ByVal projekte As Collection, ByVal monat As Collection, _
                            ByVal saison As Object, ByVal cfg As Object) As Object
    Dim inp As Object, rec As Object, ids As Object, vs As Collection, vid As String, d As Object, per As Long
    Dim a As Variant, eur As Variant

    Set inp = NewDict()
    Set vs = New Collection
    Set ids = NewDict()
    For Each rec In vertraege
        vid = CStr(rec(COL_VERTRAG_ID))
        If Len(vid) > 0 And Not IsFalse(rec(COL_AKTIV)) And UCase$(CStr(rec(COL_STATUS))) <> "STORNIERT" Then
            If Not ids.Exists(vid) Then
                vs.Add rec
                ids.Add vid, rec
            End If
        End If
    Next rec
    inp.Add "V", vs
    inp.Add "IDS", ids

    Set d = NewDict()
    For Each rec In zuordnungen
        vid = CStr(rec(COL_VERTRAG_ID))
        If Not d.Exists(vid) Then d.Add vid, New Collection
        d(vid).Add rec
    Next rec
    inp.Add "ZU_V", d
    inp.Add "ZU", zuordnungen

    Set d = NewDict()
    For Each rec In mitarbeiter
        If Not d.Exists(CStr(rec(COL_MA_ID))) Then d.Add CStr(rec(COL_MA_ID)), rec
    Next rec
    inp.Add "MA", d

    Set d = NewDict()
    For Each rec In projekte
        If Not d.Exists(CStr(rec(COL_PROJEKT_ID))) Then d.Add CStr(rec(COL_PROJEKT_ID)), rec
    Next rec
    inp.Add "PROJ", d

    ' Ist je Vertrag und Periode: Array(PT, EUR, EUR vorhanden)
    Set d = NewDict()
    For Each rec In monat
        vid = CStr(rec(COL_VERTRAG_ID))
        If ids.Exists(vid) And modMaint.IsNumberValue(rec(COL_PERIODE)) Then
            per = CLng(rec(COL_PERIODE))
            If Not d.Exists(vid) Then d.Add vid, NewDict()
            If d(vid).Exists(per) Then a = d(vid)(per) Else a = Array(0#, 0#, False)
            a(0) = a(0) + Num(rec(COL_PT))
            eur = rec(COL_EUR)
            If modMaint.IsNumberValue(eur) Then
                a(1) = a(1) + CDbl(eur)
                a(2) = True
            End If
            d(vid)(per) = a
        End If
    Next rec
    inp.Add "MON_V", d
    inp.Add "MON", monat

    ' Monatswerte je Mitarbeiter (nur berechnete Vertraege), damit die MA-Auswertung nicht je MA alle Zeilen liest
    Set d = NewDict()
    For Each rec In monat
        If ids.Exists(CStr(rec(COL_VERTRAG_ID))) And Len(CStr(rec(COL_MA_ID))) > 0 And modMaint.IsNumberValue(rec(COL_PERIODE)) Then
            If Not d.Exists(CStr(rec(COL_MA_ID))) Then d.Add CStr(rec(COL_MA_ID)), New Collection
            d(CStr(rec(COL_MA_ID))).Add rec
        End If
    Next rec
    inp.Add "MON_MA", d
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
Public Function CalcAll(ByVal inp As Object, ByVal D As Date) As Object
    Dim res As Object, vRes As Object, ist As Object, v As Object, o As Object
    Set res = NewDict()
    Set vRes = NewDict()
    Set ist = NewDict()
    For Each v In inp("V")
        Set o = CalcVertrag(v, inp, D, ist)
        vRes.Add CStr(v(COL_VERTRAG_ID)), o
    Next v
    res.Add "VERTRAG", vRes
    res.Add "IST", ist
    res.Add "MA", CalcMitarbeiter(inp, D)
    res.Add "PROJEKT", CalcProjekte(inp, D, vRes)
    Set CalcAll = res
End Function

Private Function CalcVertrag(ByVal v As Object, ByVal inp As Object, ByVal D As Date, ByVal ist As Object) As Object
    Dim o As Object, vid As String, mon As Object, pd As Long, p As Variant, pts As Object, eurs As Object
    Dim istPt As Double, istEur As Double, S As Date, E As Date, hasTime As Boolean, budgetPt As Variant, budgetEur As Variant
    Dim zus As Collection, z As Object, soll As Double, gepflegt As Boolean, von As Date, bis As Date
    Dim ms As Collection, a As Double, n As Long, per As Long, kuend As Long, vorlauf As Double
    Dim periods As Object, keys() As Long, i As Long, j As Long, t As Long, kp As Double, ke As Double, f As Variant
    Dim r As Object

    Set o = NewDict()
    vid = CStr(v(COL_VERTRAG_ID))
    For Each f In Array(COL_PROJEKT_ID, COL_LIEFERANT_ID, COL_VERTRAGSART, COL_STATUS, COL_BEZEICHNUNG)
        o(f) = CStr(v(f))
    Next f
    o(COL_START) = DateOrEmpty(v(COL_START))
    o(COL_ENDE) = DateOrEmpty(v(COL_ENDE))
    budgetPt = NumOrEmpty(v(COL_BUDGET_PT))
    budgetEur = NumOrEmpty(v(COL_BUDGET_EUR))
    o(COL_BUDGET_PT) = budgetPt
    o(COL_BUDGET_EUR) = budgetEur
    o(COL_DATENSTAND) = D
    o(COL_MA_NAMEN) = MaNamen(vid, inp)

    ' Ist bis D
    pd = Periode(D)
    Set pts = NewDict()
    Set eurs = NewDict()
    If inp("MON_V").Exists(vid) Then
        Set mon = inp("MON_V")(vid)
        For Each p In mon.Keys
            If CLng(p) <= pd Then
                pts(CLng(p)) = mon(p)(0)
                istPt = istPt + mon(p)(0)
                If mon(p)(2) Then
                    eurs(CLng(p)) = mon(p)(1)
                    istEur = istEur + mon(p)(1)
                End If
            End If
        Next p
    End If
    o(COL_IST_PT) = istPt
    o(COL_IST_EUR) = istEur
    o(COL_VERBRAUCH_PT_PCT) = Div(istPt, budgetPt)
    o(COL_VERBRAUCH_EUR_PCT) = Div(istEur, budgetEur)
    If Not IsEmpty(budgetPt) Then o(COL_REST_PT) = budgetPt - istPt Else o(COL_REST_PT) = Empty
    If Not IsEmpty(budgetEur) Then o(COL_REST_EUR) = budgetEur - istEur Else o(COL_REST_EUR) = Empty

    Set periods = NewDict()
    For Each p In pts.Keys
        periods(CLng(p)) = True
    Next p

    hasTime = (VarType(v(COL_START)) = vbDate And VarType(v(COL_ENDE)) = vbDate)
    If Not hasTime Then
        For Each f In Array(COL_ENTSCHEIDUNG_BIS, COL_LAUFZEIT_AT, COL_VERGANGEN_AT, COL_REST_AT, COL_REST_KT, COL_ZEIT_PCT, _
                            COL_SOLL_PT, COL_BURN_INDEX, COL_AVG_PT_MONAT, COL_AVG_EUR_MONAT, COL_RATE_3M, COL_RATE_6M, _
                            COL_RATE_GES, COL_TREND, COL_TREND_STEIGUNG)
            o(f) = Empty
        Next f
    Else
        S = v(COL_START)
        E = v(COL_ENDE)
        If modMaint.IsNumberValue(v(COL_KUEND_FRIST_TAGE)) Then kuend = CLng(v(COL_KUEND_FRIST_TAGE))
        If modMaint.IsNumberValue(v(COL_BESCHAFF_VORLAUF_TAGE)) Then
            vorlauf = CDbl(v(COL_BESCHAFF_VORLAUF_TAGE))
        Else
            vorlauf = inp("CFG")("VORLAUF")
        End If
        o(COL_ENTSCHEIDUNG_BIS) = CDate(E - kuend - vorlauf)
        o(COL_LAUFZEIT_AT) = AT(S, E)
        o(COL_VERGANGEN_AT) = AT(S, MinD(D, E))
        o(COL_REST_AT) = AT(MaxD(D + 1, S), E)
        o(COL_REST_KT) = CLng(E - D)
        o(COL_ZEIT_PCT) = Div(o(COL_VERGANGEN_AT), o(COL_LAUFZEIT_AT))

        ' Soll: Auslastung x Arbeitstage, sonst Budget x Zeitfortschritt
        If inp("ZU_V").Exists(vid) Then
            For Each z In inp("ZU_V")(vid)
                If Not IsFalse(z(COL_AKTIV)) And modMaint.IsNumberValue(z(COL_AUSLASTUNG_PCT)) Then
                    gepflegt = True
                    von = S
                    If VarType(z(COL_GUELTIG_AB)) = vbDate Then von = MaxD(S, z(COL_GUELTIG_AB))
                    bis = MinD(D, E)
                    If VarType(z(COL_GUELTIG_BIS)) = vbDate Then bis = MinD(bis, z(COL_GUELTIG_BIS))
                    soll = soll + CDbl(z(COL_AUSLASTUNG_PCT)) * AT(von, bis)
                End If
            Next z
        End If
        If gepflegt Then
            o(COL_SOLL_PT) = soll
        ElseIf Not IsEmpty(budgetPt) And Not IsEmpty(o(COL_ZEIT_PCT)) Then
            o(COL_SOLL_PT) = budgetPt * o(COL_ZEIT_PCT)
        Else
            o(COL_SOLL_PT) = Empty
        End If
        o(COL_BURN_INDEX) = Empty
        If Not IsEmpty(o(COL_ZEIT_PCT)) Then
            If o(COL_ZEIT_PCT) >= inp("CFG")("BURN_MIN") Then o(COL_BURN_INDEX) = Div(o(COL_VERBRAUCH_PT_PCT), o(COL_ZEIT_PCT))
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
            o(COL_RATE_GES) = PeriodRate(ms, 1, n, pts, inp("SAISON"))
            If n >= 6 Then o(COL_RATE_6M) = PeriodRate(ms, n - 5, n, pts, inp("SAISON")) Else o(COL_RATE_6M) = o(COL_RATE_GES)
            If n >= 3 Then o(COL_RATE_3M) = PeriodRate(ms, n - 2, n, pts, inp("SAISON")) Else o(COL_RATE_3M) = o(COL_RATE_GES)
            o(COL_AVG_PT_MONAT) = SumOver(ms, 1, n, pts) / n
            o(COL_AVG_EUR_MONAT) = SumOver(ms, 1, n, eurs) / n
        Else
            For Each f In Array(COL_RATE_GES, COL_RATE_6M, COL_RATE_3M, COL_AVG_PT_MONAT, COL_AVG_EUR_MONAT)
                o(f) = Empty
            Next f
        End If
        SetTrend o, ms, pts, inp("CFG")("TREND")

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
            Set r = NewDict()
            r(COL_VERTRAG_ID) = vid
            r(COL_PERIODE) = keys(i)
            r(COL_TYP) = "IST"
            r(COL_PT) = Num(pts(keys(i)))
            r(COL_EUR) = Num(eurs(keys(i)))
            kp = kp + r(COL_PT)
            ke = ke + r(COL_EUR)
            r(COL_KUM_PT) = kp
            r(COL_KUM_EUR) = ke
            r(COL_BUDGET_PT) = budgetPt
            r(COL_BUDGET_EUR) = budgetEur
            ist.Add vid & "|" & keys(i), r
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
    o(COL_TREND) = Empty
    o(COL_TREND_STEIGUNG) = Empty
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
        o(COL_TREND) = "STABIL"
        Exit Sub
    End If
    rel = slope / my
    o(COL_TREND_STEIGUNG) = rel
    If rel > schwelle Then
        o(COL_TREND) = "STEIGEND"
    ElseIf rel < -schwelle Then
        o(COL_TREND) = "FALLEND"
    Else
        o(COL_TREND) = "STABIL"
    End If
End Sub

' Namen der aktiv zugeordneten Mitarbeiter, sortiert, mit "; " getrennt
Private Function MaNamen(ByVal vid As String, ByVal inp As Object) As String
    Dim z As Object, c As Collection, nm As String, i As Long, placed As Boolean, s As String, x As Variant, m As Object
    If Not inp("ZU_V").Exists(vid) Then Exit Function
    Set c = New Collection
    For Each z In inp("ZU_V")(vid)
        If Not IsFalse(z(COL_AKTIV)) And inp("MA").Exists(CStr(z(COL_MA_ID))) Then
            Set m = inp("MA")(CStr(z(COL_MA_ID)))
            nm = CStr(m(COL_NACHNAME)) & ", " & CStr(m(COL_VORNAME))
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

Private Function CalcMitarbeiter(ByVal inp As Object, ByVal D As Date) As Object
    Dim res As Object, mas As Object, z As Object, ids As Object, vid As String, rec As Object, pd As Long, p3 As Long
    Dim ma As Variant, o As Object, v As Object, anz As Object, soll As Double, mitSoll As Object, wVon As Date
    Dim von As Date, bis As Date, istPt As Double, istEur As Double, pt3 As Double, per As Long, m As Object

    Set res = NewDict()
    Set ids = inp("IDS")
    pd = Periode(D)
    p3 = PrevPer(PrevPer(pd))
    wVon = PerStart(p3)

    ' Mitarbeiter mit aktiver Zuordnung oder Ist auf berechneten Vertraegen (Reihenfolge des Auftretens)
    Set mas = NewDict()
    For Each z In inp("ZU")
        vid = CStr(z(COL_VERTRAG_ID))
        If Not IsFalse(z(COL_AKTIV)) And ids.Exists(vid) Then
            If Not mas.Exists(CStr(z(COL_MA_ID))) Then mas.Add CStr(z(COL_MA_ID)), New Collection
            mas(CStr(z(COL_MA_ID))).Add z
        End If
    Next z
    For Each ma In inp("MON_MA").Keys
        If Not mas.Exists(CStr(ma)) Then
            For Each rec In inp("MON_MA")(ma)
                If CLng(rec(COL_PERIODE)) <= pd Then
                    mas.Add CStr(ma), New Collection
                    Exit For
                End If
            Next rec
        End If
    Next ma

    For Each ma In mas.Keys
        Set anz = NewDict()
        Set mitSoll = NewDict()
        soll = 0
        For Each z In mas(ma)
            Set v = ids(CStr(z(COL_VERTRAG_ID)))
            If VarType(v(COL_START)) = vbDate And VarType(v(COL_ENDE)) = vbDate Then
                If v(COL_START) <= D And D <= v(COL_ENDE) And ZuAm(z, D) Then anz(CStr(v(COL_VERTRAG_ID))) = True
                If modMaint.IsNumberValue(z(COL_AUSLASTUNG_PCT)) Then
                    von = MaxD(wVon, v(COL_START))
                    If VarType(z(COL_GUELTIG_AB)) = vbDate Then von = MaxD(von, z(COL_GUELTIG_AB))
                    bis = MinD(D, v(COL_ENDE))
                    If VarType(z(COL_GUELTIG_BIS)) = vbDate Then bis = MinD(bis, z(COL_GUELTIG_BIS))
                    soll = soll + CDbl(z(COL_AUSLASTUNG_PCT)) * AT(von, bis)
                    mitSoll(CStr(v(COL_VERTRAG_ID))) = True
                End If
            End If
        Next z
        istPt = 0
        istEur = 0
        pt3 = 0
        If inp("MON_MA").Exists(CStr(ma)) Then
            For Each rec In inp("MON_MA")(CStr(ma))
                per = CLng(rec(COL_PERIODE))
                If per <= pd Then
                    istPt = istPt + Num(rec(COL_PT))
                    istEur = istEur + Num(rec(COL_EUR))
                    If per >= p3 And mitSoll.Exists(CStr(rec(COL_VERTRAG_ID))) Then pt3 = pt3 + Num(rec(COL_PT))
                End If
            Next rec
        End If
        Set o = NewDict()
        If inp("MA").Exists(CStr(ma)) Then
            Set m = inp("MA")(CStr(ma))
            o(COL_NAME) = CStr(m(COL_NACHNAME)) & ", " & CStr(m(COL_VORNAME))
            o(COL_MA_ART) = CStr(m(COL_MA_ART))
        Else
            o(COL_NAME) = ", "
            o(COL_MA_ART) = Empty
        End If
        o(COL_DATENSTAND) = D
        o(COL_ANZ_VERTRAEGE_AKTIV) = anz.Count
        o(COL_IST_PT) = istPt
        o(COL_IST_EUR) = istEur
        If soll <> 0 Then o(COL_AUSLASTUNG_PCT) = pt3 / soll Else o(COL_AUSLASTUNG_PCT) = Empty
        res.Add CStr(ma), o
    Next ma
    Set CalcMitarbeiter = res
End Function

Private Function ZuAm(ByVal z As Object, ByVal D As Date) As Boolean
    ZuAm = True
    If VarType(z(COL_GUELTIG_AB)) = vbDate Then
        If z(COL_GUELTIG_AB) > D Then ZuAm = False
    End If
    If VarType(z(COL_GUELTIG_BIS)) = vbDate Then
        If z(COL_GUELTIG_BIS) < D Then ZuAm = False
    End If
End Function

Private Function CalcProjekte(ByVal inp As Object, ByVal D As Date, ByVal vRes As Object) As Object
    Dim res As Object, pids As Object, p As Variant, v As Object, o As Object, pr As Object, sumB As Double
    Dim sumIst As Double, anz As Long, pid As String
    Set res = NewDict()
    Set pids = NewDict()
    For Each p In inp("PROJ").Keys
        pids(CStr(p)) = True
    Next p
    For Each v In inp("V")
        If Len(CStr(v(COL_PROJEKT_ID))) > 0 Then pids(CStr(v(COL_PROJEKT_ID))) = True
    Next v
    For Each p In SortedKeys(pids)
        pid = CStr(p)
        sumB = 0
        sumIst = 0
        anz = 0
        For Each v In inp("V")
            If CStr(v(COL_PROJEKT_ID)) = pid Then
                anz = anz + 1
                sumB = sumB + Num(v(COL_BUDGET_EUR))
                sumIst = sumIst + vRes(CStr(v(COL_VERTRAG_ID)))(COL_IST_EUR)
            End If
        Next v
        Set o = NewDict()
        If inp("PROJ").Exists(pid) Then
            Set pr = inp("PROJ")(pid)
            o(COL_PROJEKTNAME) = CStr(pr(COL_PROJEKTNAME))
            o(COL_VERANTWORTLICHER) = CStr(pr(COL_VERANTWORTLICHER))
            o(COL_BUDGET_EUR) = NumOrEmpty(pr(COL_BUDGET_EUR))
        Else
            o(COL_PROJEKTNAME) = Empty
            o(COL_VERANTWORTLICHER) = Empty
            o(COL_BUDGET_EUR) = Empty
        End If
        o(COL_DATENSTAND) = D
        o(COL_SUMME_VERTRAGSBUDGET_EUR) = sumB
        o(COL_IST_EUR) = sumIst
        o(COL_ANZ_VERTRAEGE) = anz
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
' Neuberechnung und Schreiben
'------------------------------------------------------------------------------

' Berechnet alles neu und schreibt tbl_Kennzahl, tbl_Forecast_Monat, tbl_MA_Kennzahl, tbl_Projekt_Kennzahl.
Public Function Recalculate() As String
    Dim D As Date, inp As Object, res As Object, t0 As Double, nr As Long, ds As String
    On Error GoTo EH
    t0 = Timer
    modConfig.Reload    ' Aenderungen in S_Config ohne Neustart wirksam
    modApp.BeginBulk modText.T("CALC_LAEUFT")
    modCalendar.Reset
    D = CurrentDatenstand()
    Set inp = LoadInputs()
    Set res = CalcAll(inp, D)
    WriteResult T_KENNZAHL, res("VERTRAG"), COL_VERTRAG_ID
    WriteResult T_FORECAST_MONAT, res("IST"), ""
    WriteResult T_MA_KENNZAHL, res("MA"), COL_MA_ID
    WriteResult T_PROJEKT_KENNZAHL, res("PROJEKT"), COL_PROJEKT_ID
    modApp.EndBulk
    modLog.LogInfo "modCalc", "Recalculate", "Datenstand " & Format$(D, "yyyy-mm-dd") & ", " & res("VERTRAG").Count & _
                   " Vertraege, " & Format$(Timer - t0, "0.0") & " s"
    Recalculate = modText.T("CALC_FERTIG", modUI.FormatUserDate(D), CStr(res("VERTRAG").Count), _
                            CStr(res("MA").Count), Format$(Timer - t0, "0.0"))
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modApp.EndBulk True
    Err.Raise nr, "modCalc.Recalculate", ds
End Function

' Ersetzt den Tabelleninhalt; keyCol = Spalte, die den Schluessel des Dictionaries aufnimmt ("" = in den Feldern)
Private Sub WriteResult(ByVal tableName As String, ByVal rows As Object, ByVal keyCol As String)
    Dim tb As clsTable, k As Variant, o As Object, r As Long, f As Variant
    Set tb = New clsTable
    tb.Init tableName
    tb.Load True
    For Each k In rows.Keys
        Set o = rows(k)
        r = tb.AddRow
        If Len(keyCol) > 0 Then tb.SetValue r, keyCol, CStr(k)
        For Each f In o.Keys
            If tb.HasColumn(CStr(f)) Then tb.SetValue r, CStr(f), o(f)
        Next f
    Next k
    tb.Flush
End Sub
