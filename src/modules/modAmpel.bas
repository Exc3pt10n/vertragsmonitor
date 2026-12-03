Attribute VB_Name = "modAmpel"
'==============================================================================
' modAmpel - Ampellogik (docs Kap. 14), Phase 7a
' Spezifikation und Erwartungswerte: tools/reference_ampel.py
'
'   Set sw = LoadSchwellen()                     ' bzw. BuildSchwellen(datensaetze) im Test
'   Set det = Apply(inp, res, D, sw, internPersonenbezug)
'       -> ergaenzt res("VERTRAG"/"MA"/"PROJEKT") um AMPEL, AMPEL_WERT, AMPEL_GRUND, EXPOSURE_EUR, RISIKO_SCORE,
'          ANZ_KRITISCH bzw. ANZ_ROT/GELB/GRAU; liefert die Detailzeilen (tbl_Ampel_Detail).
'
' Interner Schluessel "_GRUENDE" (Indikatorcodes, rot zuerst) dient den Tests; er wird nicht geschrieben.
' Bezugstag aller Tagesangaben ist der Datenstand D.
'==============================================================================
Option Explicit

Public Const ROT As String = "ROT"
Public Const GELB As String = "GELB"
Public Const GRAU As String = "GRAU"
Public Const GRUEN As String = "GRUEN"
Public Const NA As String = "NA"
Private Const UNTERAUSSCH_DEFAULT As Double = 0.25
Private Const MAX_GRUND As Long = 2000

' Hilfs-Dictionary, je Aufruf geleert statt neu angelegt (CreateObject je Element ist teuer)
Private mVids As Object

Private Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbBinaryCompare
    Set NewDict = d
End Function

Private Function Scratch(ByRef d As Object) As Object
    If d Is Nothing Then Set d = NewDict() Else d.RemoveAll
    Set Scratch = d
End Function

Public Function Indikatoren() As Variant
    Indikatoren = Array("LAUFZEIT", "ENTSCHEIDUNG", "BUDGET_PT", "BUDGET_EUR", "REST_PT", "BURN_INDEX", "FORECAST", _
                        "REICHWEITE", "UNTERAUSSCHOEPFUNG", "JAHRESZIEL_UEBER", "JAHRESZIEL_UNTER", "NACH_ENDE", _
                        "DATENQUALITAET", "EINSATZDAUER", "KONDITION")
End Function

' Feldreihenfolge der Detailzeilen (Arrays) fuer tbl_Ampel_Detail
Public Function DetailFelder() As Variant
    DetailFelder = Array(COL_VERTRAG_ID, COL_INDIKATOR, COL_MESSWERT, COL_GELB_AB, COL_ROT_AB, COL_ERGEBNIS, COL_TEXT)
End Function

' Position eines Indikators in Indikatoren()
Private Function Ix(ByVal ind As String) As Long
    Select Case ind
        Case "LAUFZEIT": Ix = 0
        Case "ENTSCHEIDUNG": Ix = 1
        Case "BUDGET_PT": Ix = 2
        Case "BUDGET_EUR": Ix = 3
        Case "REST_PT": Ix = 4
        Case "BURN_INDEX": Ix = 5
        Case "FORECAST": Ix = 6
        Case "REICHWEITE": Ix = 7
        Case "UNTERAUSSCHOEPFUNG": Ix = 8
        Case "JAHRESZIEL_UEBER": Ix = 9
        Case "JAHRESZIEL_UNTER": Ix = 10
        Case "NACH_ENDE": Ix = 11
        Case "DATENQUALITAET": Ix = 12
        Case "EINSATZDAUER": Ix = 13
        Case "KONDITION": Ix = 14
    End Select
End Function

Public Function AmpelWert(ByVal ampel As String) As Long
    Select Case ampel
        Case ROT: AmpelWert = 3
        Case GELB: AmpelWert = 2
        Case GRAU: AmpelWert = 1
    End Select
End Function

'------------------------------------------------------------------------------
' Schwellen
'------------------------------------------------------------------------------

Public Function LoadSchwellen() As Object
    Dim tb As clsTable, r As Long, c As Collection
    Set c = New Collection
    Set tb = New clsTable
    tb.Init T_SCHWELLWERT
    tb.Load
    For r = 1 To tb.RowCount
        c.Add modMaint.RecordFromRow(tb, r)
    Next r
    Set LoadSchwellen = BuildSchwellen(c)
End Function

' "INDIKATOR|ART" -> Array(AKTIV, GELB_AB, ROT_AB, RICHTUNG); GELB/ROT Empty = Stufe nicht verwendet
Public Function BuildSchwellen(ByVal recs As Collection) As Object
    Dim d As Object, rec As Object, aktiv As Boolean
    Set d = NewDict()
    For Each rec In recs
        If VarType(rec.Item(COL_AKTIV)) = vbBoolean Then
            aktiv = rec.Item(COL_AKTIV)
        Else
            aktiv = (UCase$(CStr(rec.Item(COL_AKTIV))) = "TRUE" Or UCase$(CStr(rec.Item(COL_AKTIV))) = "WAHR")
        End If
        d(CStr(rec.Item(COL_INDIKATOR)) & "|" & CStr(rec.Item(COL_GILT_FUER_ART))) = _
            Array(aktiv, NumOrEmpty(rec.Item(COL_GELB_AB)), NumOrEmpty(rec.Item(COL_ROT_AB)), Trim$(CStr(rec.Item(COL_RICHTUNG))))
    Next rec
    Set BuildSchwellen = d
End Function

Private Function NumOrEmpty(ByVal v As Variant) As Variant
    If modMaint.IsNumberValue(v) Then NumOrEmpty = CDbl(v) Else NumOrEmpty = Empty
End Function

Private Function Schwelle(ByVal sw As Object, ByVal ind As String, ByVal art As String) As Variant
    If sw.Exists(ind & "|" & art) Then
        Schwelle = sw(ind & "|" & art)
    ElseIf sw.Exists(ind & "|") Then
        Schwelle = sw(ind & "|")
    End If
End Function

Private Function Vergleich(ByVal m As Double, ByVal richtung As String, ByVal s As Double) As Boolean
    Select Case richtung
        Case ">=": Vergleich = (m >= s)
        Case "<=": Vergleich = (m <= s)
        Case ">": Vergleich = (m > s)
        Case "<": Vergleich = (m < s)
    End Select
End Function

' Ampel der Jahresziele je Vertrag und Person (res("MA_JAHR"), Arrays nach modCalc.MaJahrFelder): schlechteres
' Ergebnis beider Hochrechnungen (Tempo Jahr, Tempo 4 Wochen) nach JAHRESZIEL_UNTER und JAHRESZIEL_UEBER
Public Sub ApplyMaJahr(ByVal res As Object, ByVal sw As Object)
    Dim k As Variant, a As Variant, e As String
    If Not res.Exists("MA_JAHR") Then Exit Sub
    For Each k In res("MA_JAHR").Keys
        a = res("MA_JAHR")(k)
        e = Schlechter(JzAmpel(a(14), sw), JzAmpel(a(15), sw))
        a(18) = e
        res("MA_JAHR")(k) = a
    Next k
End Sub

Private Function JzAmpel(ByVal q As Variant, ByVal sw As Object) As String
    JzAmpel = Schlechter(Bewerte(q, Schwelle(sw, "JAHRESZIEL_UNTER", "")), Bewerte(q, Schwelle(sw, "JAHRESZIEL_UEBER", "")))
End Function

' Schlechteres von zwei Ergebnissen; NA zaehlt nur, wenn beide NA sind
Private Function Schlechter(ByVal e1 As String, ByVal e2 As String) As String
    If e1 = NA Then
        Schlechter = e2
    ElseIf e2 = NA Then
        Schlechter = e1
    ElseIf AmpelWert(e2) > AmpelWert(e1) Then
        Schlechter = e2
    Else
        Schlechter = e1
    End If
End Function

' ROT / GELB / GRUEN; NA ohne Schwelle, inaktiv oder ohne Messwert
Public Function Bewerte(ByVal m As Variant, ByVal s As Variant) As String
    Bewerte = NA
    If IsEmpty(s) Or IsEmpty(m) Then Exit Function
    If Not s(0) Then Exit Function
    If Not IsEmpty(s(2)) Then
        If Vergleich(CDbl(m), CStr(s(3)), CDbl(s(2))) Then
            Bewerte = ROT
            Exit Function
        End If
    End If
    If Not IsEmpty(s(1)) Then
        If Vergleich(CDbl(m), CStr(s(3)), CDbl(s(1))) Then
            Bewerte = GELB
            Exit Function
        End If
    End If
    Bewerte = GRUEN
End Function

'------------------------------------------------------------------------------
' Gesamtampel
'------------------------------------------------------------------------------

' items: Collection von Array(Code, Ergebnis, Text). Liefert Array(Ampel, Codes, Begruendungstext).
' ROT > GELB > GRUEN; GRAU ueberschreibt nur GRUEN; Gruende: rot, dann gelb, dann Datenqualitaet.
Private Function Gesamt(ByVal items As Collection, ByVal grauText As String) As Variant
    Dim it As Variant, codes As String, txt As String, hasRot As Boolean, hasGelb As Boolean, hasGrau As Boolean
    Dim hasGruen As Boolean, amp As String, pass As Variant
    For Each pass In Array(ROT, GELB)
        For Each it In items
            If it(1) = pass Then
                codes = codes & IIf(Len(codes) > 0, "|", "") & it(0)
                txt = txt & IIf(Len(txt) > 0, "; ", "") & it(2)
            End If
        Next it
    Next pass
    For Each it In items
        Select Case it(1)
            Case ROT: hasRot = True
            Case GELB: hasGelb = True
            Case GRAU: hasGrau = True
            Case GRUEN: hasGruen = True
        End Select
    Next it
    If hasRot Then
        amp = ROT
    ElseIf hasGelb Then
        amp = GELB
    ElseIf hasGrau Then
        amp = GRAU
    ElseIf hasGruen Then
        amp = GRUEN
    Else
        amp = NA
    End If
    If hasGrau Then
        codes = codes & IIf(Len(codes) > 0, "|", "") & "DATENQUALITAET"
        txt = txt & IIf(Len(txt) > 0, "; ", "") & grauText
    End If
    ' Excel-Zellen fassen hoechstens 32.767 Zeichen; lange Projektbegruendungen kuerzen
    If Len(txt) > MAX_GRUND Then txt = Left$(txt, MAX_GRUND - 3) & "..."
    Gesamt = Array(amp, codes, txt)
End Function

'------------------------------------------------------------------------------
' Anwendung
'------------------------------------------------------------------------------

Public Function Apply(ByVal inp As Object, ByVal res As Object, ByVal D As Date, ByVal sw As Object, _
                      ByVal internPersonenbezug As Boolean) As Object
    Dim det As Object, v As Object, vid As String, t As Double
    Set det = NewDict()
    t = Timer
    For Each v In inp("V")
        vid = CStr(v.Item(COL_VERTRAG_ID))
        VertragAmpel v, res("VERTRAG")(vid), inp, sw, D, det
    Next v
    t = modCalc.Lap("Ampel Vertraege", t)
    MaAmpeln inp, res, D, sw, internPersonenbezug
    t = modCalc.Lap("Ampel Mitarbeiter", t)
    ProjektAmpeln inp, res, sw
    t = modCalc.Lap("Ampel Projekte", t)
    ApplyMaJahr res, sw
    Set Apply = det
End Function

Private Sub VertragAmpel(ByVal v As Object, ByVal k As Object, ByVal inp As Object, ByVal sw As Object, _
                         ByVal D As Date, ByVal det As Object)
    Dim art As String, status As String, vid As String, mv(0 To 14) As Variant, anw(0 To 14) As Boolean, ind As Variant
    Dim s As Variant, inds As Variant, ii As Long, txt As String, gb As Variant, rb As Variant
    Dim e As String, items As Collection, row As Object, g As Variant, expo As Double, hasTime As Boolean
    Dim dStart As Date, dEnde As Date, q1 As Variant, q2 As Variant, pe As Long, pd As Long, rec As Object, std As Double
    Dim satz As Variant, startK As Variant, cur As Object, seen As String, nachf As String, dq As Long, dqText As String
    Dim zus As Collection, z As Object, amD As Boolean, gebucht As Boolean, mas As String, offen As Double
    Dim mrec As Object, x As Variant, mw As Variant, y As Variant

    art = CStr(v.Item(COL_VERTRAGSART))
    status = UCase$(CStr(v.Item(COL_STATUS)))
    vid = CStr(v.Item(COL_VERTRAG_ID))
    inds = Indikatoren()
    If status = "AKTIV" Then
        For ii = 0 To UBound(inds)
            anw(ii) = True
        Next ii
    ElseIf status = "ENTWURF" Then
        anw(Ix("LAUFZEIT")) = True
        anw(Ix("ENTSCHEIDUNG")) = True
    End If
    hasTime = (VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate)
    If hasTime Then
        dStart = v.Item(COL_START)
        dEnde = v.Item(COL_ENDE)
    End If

    ' Messwerte (Array statt Dictionary: CreateObject ist in VBA teuer, siehe Performance-Test)
    mv(Ix("LAUFZEIT")) = k.Item(COL_REST_KT)
    mv(Ix("ENTSCHEIDUNG")) = Empty
    If VarType(k.Item(COL_ENTSCHEIDUNG_BIS)) = vbDate And UCase$(CStr(v.Item(COL_VERL_BEDARF))) <> "NEIN" Then
        mv(Ix("ENTSCHEIDUNG")) = CLng(k.Item(COL_ENTSCHEIDUNG_BIS) - D)
    End If
    mv(Ix("BUDGET_PT")) = k.Item(COL_VERBRAUCH_PT_PCT)
    mv(Ix("BUDGET_EUR")) = k.Item(COL_VERBRAUCH_EUR_PCT)
    mv(Ix("REST_PT")) = k.Item(COL_REST_PT)
    mv(Ix("BURN_INDEX")) = k.Item(COL_BURN_INDEX)
    q1 = Quote(k.Item(COL_FC_PT_ENDE), v.Item(COL_BUDGET_PT))
    q2 = Quote(k.Item(COL_FC_EUR_ENDE), v.Item(COL_BUDGET_EUR))
    If IsEmpty(q1) Then
        mv(Ix("FORECAST")) = q2
    ElseIf IsEmpty(q2) Then
        mv(Ix("FORECAST")) = q1
    ElseIf q1 > q2 Then
        mv(Ix("FORECAST")) = q1
    Else
        mv(Ix("FORECAST")) = q2
    End If
    mv(Ix("REICHWEITE")) = Empty
    If VarType(k.Item(COL_REICHWEITE_DATUM)) = vbDate And hasTime Then
        If k.Item(COL_REICHWEITE_DATUM) < dEnde Then mv(Ix("REICHWEITE")) = CLng(k.Item(COL_REICHWEITE_DATUM) - D)
    End If
    mv(Ix("UNTERAUSSCHOEPFUNG")) = Empty
    If Not IsEmpty(k.Item(COL_ZEIT_PCT)) Then
        If k.Item(COL_ZEIT_PCT) >= Unterausschoepfung(inp) Then mv(Ix("UNTERAUSSCHOEPFUNG")) = q1
    End If
    ' Jahresziel: Forecast zum 31.12. / Ziel des Jahres von D (Kap. 13a)
    mv(Ix("JAHRESZIEL_UEBER")) = k.Item(COL_JAHR_QUOTE)
    mv(Ix("JAHRESZIEL_UNTER")) = k.Item(COL_JAHR_QUOTE)
    mv(Ix("NACH_ENDE")) = Empty
    If hasTime Then
        pe = modCalc.Periode(dEnde)
        pd = modCalc.Periode(D)
        std = 0
        If inp("MON_V").Exists(vid) Then
            For Each x In inp("MON_V")(vid)
                If x > pe And x <= pd Then std = std + inp("MON_VP")(vid & "|" & x)(3)
            Next x
        End If
        mv(Ix("NACH_ENDE")) = std
    End If
    mv(Ix("KONDITION")) = Empty
    If hasTime Then
        satz = modCalc.SatzAm(vid, dStart, inp)
        If Not IsEmpty(satz) And modMaint.IsNumberValue(v.Item(COL_BUDGET_PT)) And modMaint.IsNumberValue(v.Item(COL_BUDGET_EUR)) Then
            If v.Item(COL_BUDGET_EUR) <> 0 Then mv(Ix("KONDITION")) = Abs(v.Item(COL_BUDGET_PT) * satz - v.Item(COL_BUDGET_EUR)) / v.Item(COL_BUDGET_EUR)
        End If
    End If
    ' Einsatzdauer ueber die Vorgaengerkette
    mv(Ix("EINSATZDAUER")) = Empty
    If hasTime Then
        startK = dStart
        Set cur = v
        nachf = CStr(cur.Item(COL_VORGAENGER_ID))
        seen = "|"    ' besuchte Vorgaenger (Schutz vor Zyklen)
        Do While Len(nachf) > 0
            If InStr(1, seen, "|" & nachf & "|", vbBinaryCompare) > 0 Or Not inp("ALLV").Exists(nachf) Then Exit Do
            seen = seen & nachf & "|"
            Set cur = inp("ALLV")(nachf)
            If VarType(cur.Item(COL_START)) = vbDate Then
                If cur.Item(COL_START) < startK Then startK = cur.Item(COL_START)
            End If
            nachf = CStr(cur.Item(COL_VORGAENGER_ID))
        Loop
        If dEnde < D Then mv(Ix("EINSATZDAUER")) = (CDbl(dEnde - startK) + 1) / 30.4375 Else mv(Ix("EINSATZDAUER")) = (CDbl(D - startK) + 1) / 30.4375
        If mv(Ix("EINSATZDAUER")) < 0 Then mv(Ix("EINSATZDAUER")) = 0#   ' Vertrag beginnt erst nach dem Datenstand
    End If

    ' Datenqualitaet: Anzahl erfuellter Bedingungen
    If Not inp("KOND").Exists(vid) Then
        dq = dq + 1
        dqText = AddText(dqText, modText.T("AMP_DQ_SATZ"))
    End If
    Set zus = New Collection
    If inp("ZU_V").Exists(vid) Then
        For Each z In inp("ZU_V")(vid)
            If Not IsFalseVal(z.Item(COL_AKTIV)) Then zus.Add z
        Next z
    End If
    If zus.Count = 0 Then
        dq = dq + 1
        dqText = AddText(dqText, modText.T("AMP_DQ_ZUORDNUNG"))
    End If
    If hasTime Then
        If dStart <= D And D <= dEnde Then
            amD = False
            For Each z In zus
                If ZuAmTag(z, D) And inp("MA").Exists(CStr(z.Item(COL_MA_ID))) Then
                    Set mrec = inp("MA")(CStr(z.Item(COL_MA_ID)))
                    If mrec.Exists(COL_CATS_RELEVANT) Then
                        If mrec.Item(COL_CATS_RELEVANT) = True Then amD = True
                    End If
                End If
            Next z
            If amD Then
                gebucht = False
                If inp("MON_VP").Exists(vid & "|" & modCalc.Periode(D)) Then
                    gebucht = (inp("MON_VP")(vid & "|" & modCalc.Periode(D))(0) <> 0)
                End If
                If Not gebucht Then
                    dq = dq + 1
                    dqText = AddText(dqText, modText.T("AMP_DQ_BUCHUNG"))
                End If
            End If
        End If
        s = Schwelle(sw, "DATENQUALITAET", art)
        If Not IsEmpty(s) Then
            If Not IsEmpty(s(1)) Then
                ' je Mitarbeiter einmal: offene Stunden als Collection von Array(Periode, Stunden)
                mas = "|"
                offen = 0
                For Each z In zus
                    x = CStr(z.Item(COL_MA_ID))
                    If InStr(1, mas, "|" & x & "|", vbBinaryCompare) = 0 Then
                        mas = mas & x & "|"
                        If inp("OFFEN_MA").Exists(x) Then
                            For Each y In inp("OFFEN_MA")(x)
                                If y(0) >= modCalc.Periode(dStart) And y(0) <= modCalc.Periode(D) And _
                                   y(0) <= modCalc.Periode(dEnde) Then offen = offen + y(1)
                            Next y
                        End If
                    End If
                Next z
                If offen > s(1) Then
                    dq = dq + 1
                    dqText = AddText(dqText, modText.T("AMP_DQ_OFFEN", modUI.FormatUserNumber(offen, 0)))
                End If
            End If
        End If
    End If
    mv(Ix("DATENQUALITAET")) = dq

    ' Bewertung je Indikator
    Set items = New Collection
    For ii = 0 To UBound(inds)
        ind = inds(ii)
        s = Schwelle(sw, CStr(ind), art)
        If Not anw(ii) Then
            e = NA
        ElseIf ind = "DATENQUALITAET" Then
            e = NA
            If Not IsEmpty(s) Then
                If s(0) Then
                    If dq > 0 Then e = GRAU Else e = GRUEN
                End If
            End If
        Else
            e = Bewerte(mv(ii), s)
            If ind = "FORECAST" And e <> NA Then
                If UeberMax(k.Item(COL_FC_PT_ENDE), v.Item(COL_MAX_PT)) Or UeberMax(k.Item(COL_FC_EUR_ENDE), v.Item(COL_MAX_EUR)) Then e = ROT
            End If
        End If
        mw = mv(ii)
        ' Texte nur, wo sie gebraucht werden (gelb/rot/grau) - spart viele Formatierungen
        txt = ""
        If e = ROT Or e = GELB Or e = GRAU Then txt = IndikatorText(CStr(ind), mw, k, dqText)
        items.Add Array(CStr(ind), e, txt)
        gb = Empty
        rb = Empty
        If Not IsEmpty(s) Then
            gb = s(1)
            rb = s(2)
        End If
        ' Detailzeile als Array in der Reihenfolge von DetailFelder()
        det.Add vid & "|" & CStr(ind), Array(vid, CStr(ind), mw, gb, rb, e, txt)
    Next ii

    g = Gesamt(items, IndikatorText("DATENQUALITAET", dq, k, dqText))
    k.Item(COL_AMPEL) = g(0)
    k.Item(COL_AMPEL_WERT) = AmpelWert(CStr(g(0)))
    k.Item(COL_AMPEL_GRUND) = g(2)
    k.Item("_GRUENDE") = g(1)
    expo = 0
    If modMaint.IsNumberValue(k.Item(COL_MEHRKOSTEN_EUR)) Then expo = k.Item(COL_MEHRKOSTEN_EUR)
    If det(vid & "|ENTSCHEIDUNG")(5) = ROT And UCase$(CStr(v.Item(COL_VERL_BEDARF))) = "JA" Then
        If modMaint.IsNumberValue(k.Item(COL_AVG_EUR_MONAT)) Then expo = expo + k.Item(COL_AVG_EUR_MONAT)
    End If
    k.Item(COL_EXPOSURE_EUR) = expo
    k.Item(COL_RISIKO_SCORE) = k.Item(COL_AMPEL_WERT) * 1000000# + expo
End Sub

Private Function Unterausschoepfung(ByVal inp As Object) As Double
    Unterausschoepfung = UNTERAUSSCH_DEFAULT
    If inp("CFG").Exists("UNTERAUSSCH") Then Unterausschoepfung = inp("CFG")("UNTERAUSSCH")
End Function

Private Function Quote(ByVal a As Variant, ByVal b As Variant) As Variant
    Quote = Empty
    If Not modMaint.IsNumberValue(a) Or Not modMaint.IsNumberValue(b) Then Exit Function
    If b = 0 Then Exit Function
    Quote = a / b
End Function

Private Function UeberMax(ByVal fc As Variant, ByVal mx As Variant) As Boolean
    If modMaint.IsNumberValue(fc) And modMaint.IsNumberValue(mx) Then UeberMax = (fc > mx)
End Function

Private Function IsFalseVal(ByVal v As Variant) As Boolean
    If VarType(v) = vbBoolean Then IsFalseVal = (v = False)
End Function

Private Function ZuAmTag(ByVal z As Object, ByVal d As Date) As Boolean
    ZuAmTag = True
    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then
        If z.Item(COL_GUELTIG_AB) > d Then ZuAmTag = False
    End If
    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then
        If z.Item(COL_GUELTIG_BIS) < d Then ZuAmTag = False
    End If
End Function

Private Function AddText(ByVal s As String, ByVal t As String) As String
    AddText = s & IIf(Len(s) > 0, ", ", "") & t
End Function

Private Function Pct(ByVal v As Variant) As String
    If modMaint.IsNumberValue(v) Then Pct = Format$(v, "0.0%")
End Function

' Zahl mit Vorzeichen (+/-), ohne Nachkommastellen; leer -> "-"
Private Function Signed(ByVal v As Variant) As String
    If Not modMaint.IsNumberValue(v) Then
        Signed = "-"
    ElseIf v > 0 Then
        Signed = "+" & modUI.FormatUserNumber(v, 0)
    Else
        Signed = modUI.FormatUserNumber(v, 0)
    End If
End Function

' Begruendungstext je Indikator (Vorlagen AMP_* in texte.csv)
Private Function IndikatorText(ByVal ind As String, ByVal mw As Variant, ByVal k As Object, ByVal dqText As String) As String
    Dim a As String, b As String, c As String, d As String
    Select Case ind
        Case "LAUFZEIT"
            b = modUI.FormatUserDate(k.Item(COL_ENDE))
            If modMaint.IsNumberValue(mw) Then
                If mw < 0 Then
                    a = CStr(-mw)
                    IndikatorText = modText.T("AMP_LAUFZEIT_VORBEI", a, b)
                    Exit Function
                End If
            End If
            a = CStr(mw)
            IndikatorText = modText.T("AMP_LAUFZEIT", a, b)
        Case "ENTSCHEIDUNG"
            a = modUI.FormatUserDate(k.Item(COL_ENTSCHEIDUNG_BIS))
            If modMaint.IsNumberValue(mw) Then
                If mw < 0 Then
                    b = CStr(-mw)
                    IndikatorText = modText.T("AMP_ENTSCHEIDUNG_VORBEI", a, b)
                    Exit Function
                End If
            End If
            b = CStr(mw)
            IndikatorText = modText.T("AMP_ENTSCHEIDUNG", a, b)
        Case "BUDGET_PT"
            a = Pct(mw)
            IndikatorText = modText.T("AMP_BUDGET_PT", a)
        Case "BUDGET_EUR"
            a = Pct(mw)
            IndikatorText = modText.T("AMP_BUDGET_EUR", a)
        Case "UNTERAUSSCHOEPFUNG"
            a = Pct(mw)
            IndikatorText = modText.T("AMP_UNTERAUSSCHOEPFUNG", a)
        Case "KONDITION"
            a = Pct(mw)
            IndikatorText = modText.T("AMP_KONDITION", a)
        Case "JAHRESZIEL_UEBER", "JAHRESZIEL_UNTER"
            a = modUI.FormatUserNumber(k.Item(COL_JAHR_FC_PT), 1)
            b = modUI.FormatUserNumber(k.Item(COL_JAHR_ZIEL_PT), 1)
            c = Pct(mw)
            d = CStr(k.Item(COL_JAHR))
            If ind = "JAHRESZIEL_UEBER" Then
                IndikatorText = modText.T("AMP_JAHRESZIEL_UEBER", a, b, c, d)
            Else
                IndikatorText = modText.T("AMP_JAHRESZIEL_UNTER", a, b, c, d)
            End If
        Case "REST_PT"
            a = modUI.FormatUserNumber(-Val(CStr(Nz0(mw))), 1)
            IndikatorText = modText.T("AMP_REST_PT", a)
        Case "BURN_INDEX"
            a = modUI.FormatUserNumber(mw, 2)
            IndikatorText = modText.T("AMP_BURN_INDEX", a)
        Case "FORECAST"
            a = modUI.FormatUserNumber(k.Item(COL_FC_PT_ENDE), 0)
            b = Pct(mw)
            c = Signed(k.Item(COL_FC_ABW_PT))
            d = Signed(k.Item(COL_FC_ABW_EUR))
            IndikatorText = modText.T("AMP_FORECAST", a, b, c, d)
        Case "REICHWEITE"
            a = modUI.FormatUserDate(k.Item(COL_REICHWEITE_DATUM))
            IndikatorText = modText.T("AMP_REICHWEITE", a)
        Case "NACH_ENDE"
            a = modUI.FormatUserNumber(mw, 1)
            IndikatorText = modText.T("AMP_NACH_ENDE", a)
        Case "DATENQUALITAET"
            IndikatorText = modText.T("AMP_DATENQUALITAET", dqText)
        Case "EINSATZDAUER"
            a = modUI.FormatUserNumber(mw, 0)
            IndikatorText = modText.T("AMP_EINSATZDAUER", a)
        Case Else
            IndikatorText = ind
    End Select
End Function

Private Function Nz0(ByVal v As Variant) As Variant
    If modMaint.IsNumberValue(v) Then Nz0 = Str$(v) Else Nz0 = "0"
End Function

'------------------------------------------------------------------------------
' Mitarbeiter und Projekte
'------------------------------------------------------------------------------

Private Sub MaAmpeln(ByVal inp As Object, ByVal res As Object, ByVal D As Date, ByVal sw As Object, _
                     ByVal internPersonenbezug As Boolean)
    Dim ma As Variant, o As Object, z As Object, v As Object, items As Collection, vids As Object, ueb As Double
    Dim e As String, g As Variant, vid As Variant, anzRot As Long, a As String, zs As Collection
    For Each ma In res("MA").Keys
        Set o = res("MA")(ma)
        If Not internPersonenbezug And CStr(o.Item(COL_MA_ART)) = "INTERN" Then
            o.Item(COL_AMPEL) = Empty
            o.Item(COL_AMPEL_WERT) = Empty
            o.Item(COL_AMPEL_GRUND) = Empty
            o.Item(COL_ANZ_KRITISCH) = Empty
            o.Item("_GRUENDE") = Empty
        Else
            Set vids = Scratch(mVids)
            ueb = 0
            Set zs = New Collection
            If inp("ZU_MA").Exists(CStr(ma)) Then Set zs = inp("ZU_MA")(CStr(ma))
            For Each z In zs
                If Not IsFalseVal(z.Item(COL_AKTIV)) And inp("IDS").Exists(CStr(z.Item(COL_VERTRAG_ID))) Then
                    Set v = inp("IDS")(CStr(z.Item(COL_VERTRAG_ID)))
                    If ZuAmTag(z, D) And VarType(v.Item(COL_START)) = vbDate And VarType(v.Item(COL_ENDE)) = vbDate Then
                        If v.Item(COL_START) <= D And D <= v.Item(COL_ENDE) Then
                            vids(CStr(v.Item(COL_VERTRAG_ID))) = True
                            If modMaint.IsNumberValue(z.Item(COL_AUSLASTUNG_PCT)) Then ueb = ueb + z.Item(COL_AUSLASTUNG_PCT)
                        End If
                    End If
                End If
            Next z
            Set items = New Collection
            anzRot = 0
            For Each vid In SortedKeys(vids)
                a = CStr(res("VERTRAG")(vid).Item(COL_AMPEL))
                items.Add Array(CStr(vid), a, modText.T("AMP_VERTRAG", CStr(vid), CStr(res("VERTRAG")(vid).Item(COL_AMPEL_GRUND))))
                If a = ROT Then anzRot = anzRot + 1
            Next vid
            e = Bewerte(ueb, Schwelle(sw, "UEBERBUCHUNG", ""))
            items.Add Array("UEBERBUCHUNG", e, modText.T("AMP_UEBERBUCHUNG", Pct(ueb)))
            g = Gesamt(items, modText.T("AMP_DQ_VERTRAEGE"))
            o.Item(COL_AMPEL) = g(0)
            o.Item(COL_AMPEL_WERT) = AmpelWert(CStr(g(0)))
            o.Item(COL_AMPEL_GRUND) = g(2)
            o.Item(COL_ANZ_KRITISCH) = anzRot
            o.Item("_GRUENDE") = g(1)
        End If
    Next ma
End Sub

Private Sub ProjektAmpeln(ByVal inp As Object, ByVal res As Object, ByVal sw As Object)
    Dim pid As Variant, o As Object, v As Object, vids As Collection, items As Collection, vid As Variant, a As String
    Dim nRot As Long, nGelb As Long, nGrau As Long, expo As Double, e As String, g As Variant, jeProj As Object
    ' Vertrags-IDs je Projekt einmal sammeln (ein Dictionary fuer alle Projekte)
    Set jeProj = NewDict()
    For Each v In inp("V")
        If Not jeProj.Exists(CStr(v.Item(COL_PROJEKT_ID))) Then jeProj.Add CStr(v.Item(COL_PROJEKT_ID)), New Collection
        jeProj(CStr(v.Item(COL_PROJEKT_ID))).Add CStr(v.Item(COL_VERTRAG_ID))
    Next v
    For Each pid In res("PROJEKT").Keys
        Set o = res("PROJEKT")(pid)
        Set vids = New Collection
        If jeProj.Exists(CStr(pid)) Then Set vids = jeProj(CStr(pid))
        Set items = New Collection
        nRot = 0
        nGelb = 0
        nGrau = 0
        expo = 0
        For Each vid In SortedList(vids)
            a = CStr(res("VERTRAG")(vid).Item(COL_AMPEL))
            items.Add Array(CStr(vid), a, modText.T("AMP_VERTRAG", CStr(vid), CStr(res("VERTRAG")(vid).Item(COL_AMPEL_GRUND))))
            Select Case a
                Case ROT: nRot = nRot + 1
                Case GELB: nGelb = nGelb + 1
                Case GRAU: nGrau = nGrau + 1
            End Select
            expo = expo + res("VERTRAG")(vid).Item(COL_EXPOSURE_EUR)
        Next vid
        e = Bewerte(Quote(o.Item(COL_FC_EUR), o.Item(COL_BUDGET_EUR)), Schwelle(sw, "PROJEKTBUDGET", ""))
        items.Add Array("PROJEKTBUDGET", e, modText.T("AMP_PROJEKTBUDGET", Pct(Quote(o.Item(COL_FC_EUR), o.Item(COL_BUDGET_EUR)))))
        g = Gesamt(items, modText.T("AMP_DQ_VERTRAEGE"))
        o.Item(COL_AMPEL) = g(0)
        o.Item(COL_AMPEL_WERT) = AmpelWert(CStr(g(0)))
        o.Item(COL_AMPEL_GRUND) = g(2)
        o.Item(COL_ANZ_ROT) = nRot
        o.Item(COL_ANZ_GELB) = nGelb
        o.Item(COL_ANZ_GRAU) = nGrau
        o.Item(COL_EXPOSURE_EUR) = expo
        o.Item("_GRUENDE") = g(1)
    Next pid
End Sub

Private Function SortedKeys(ByVal d As Object) As Collection
    Set SortedKeys = SortedList(d.Keys)
End Function

' Werte (Collection oder Array) als Texte aufsteigend sortiert (binaer)
Private Function SortedList(ByVal werte As Variant) As Collection
    Dim res As Collection, k As Variant, i As Long, placed As Boolean
    Set res = New Collection
    For Each k In werte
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
    Set SortedList = res
End Function
