Attribute VB_Name = "modKonfiguration"
'==============================================================================
' modKonfiguration - Parameter (tbl_Config) und Ampel-Schwellwerte (tbl_Schwellwert) pruefen und speichern
' Formular: frmKonfiguration (nur ADMIN darf speichern). docs Kap. 9 (frmKonfiguration), Kap. 14.
'
' Aenderungen sammelt das Formular als "offene Aenderungen" (Dictionary Schluessel -> Wert) und speichert sie
' zusammen - so lassen sich z. B. die Forecastgewichte (Summe 1) gemeinsam aendern.
'   err = ParseParameter(key, typ, text, wert)          ' Eingabe pruefen und umwandeln ("" = in Ordnung)
'   Set errs = SaveParameter(offen)                     ' alle offenen Parameter pruefen und speichern
'   err = ParseSchwelle(aktiv, gelbText, rotText, richtung, wert)   ' wert = Array(AKTIV, GELB_AB, ROT_AB)
'   Set errs = SaveSchwellen(offen)                     ' Schluessel = SchwelleKey(Indikator, Art)
' Neue Werte wirken ab der naechsten Neuberechnung (modCalc.Recalculate).
'==============================================================================
Option Explicit

Public Const TYP_NUM As String = "NUM"
Public Const TYP_TEXT As String = "TEXT"
Public Const TYP_BOOL As String = "BOOL"
Public Const TYP_DATUM As String = "DATUM"
Private Const EPS As Double = 0.000001

'------------------------------------------------------------------------------
' Parameter
'------------------------------------------------------------------------------

' Parameter, die nur der Build setzt
Public Function IsEditable(ByVal key As String) As Boolean
    Select Case UCase$(key)
        Case "SCHEMA_VERSION", "CATS_ARCHIV_BIS": IsEditable = False
        Case Else: IsEditable = True
    End Select
End Function

' Eingabe eines Parameters pruefen und in den gespeicherten Typ umwandeln. Rueckgabe: Fehlertext oder "".
Public Function ParseParameter(ByVal key As String, ByVal typ As String, ByVal text As String, _
                               ByRef wert As Variant) As String
    Dim ok As Boolean, x As Variant, k As String
    k = UCase$(Trim$(key))
    text = Trim$(text)
    wert = Empty
    If Not IsEditable(k) Then
        ParseParameter = modText.T("KF_ERR_NICHT_AENDERBAR", key)
        Exit Function
    End If
    Select Case UCase$(Trim$(typ))
        Case TYP_NUM
            x = modUI.ParseUserNumber(text, ok)
            If Not ok Or IsEmpty(x) Then
                ParseParameter = modText.T("KF_ERR_ZAHL", key)
                Exit Function
            End If
            ParseParameter = CheckRange(k, CDbl(x))
            If Len(ParseParameter) = 0 Then wert = CDbl(x)
        Case TYP_BOOL
            Select Case LCase$(text)
                Case "ja", "wahr", "true", "1", "x": wert = True
                Case "nein", "falsch", "false", "0": wert = False
                Case Else: ParseParameter = modText.T("KF_ERR_BOOL", key)
            End Select
        Case TYP_DATUM
            x = modUI.ParseUserDate(text, ok)
            If Not ok Or IsEmpty(x) Then ParseParameter = modText.T("KF_ERR_DATUM", key) Else wert = x
        Case Else
            ParseParameter = CheckText(k, text, wert)
    End Select
End Function

' Wertebereiche der Zahlenparameter
Private Function CheckRange(ByVal k As String, ByVal x As Double) As String
    Select Case k
        Case "FC_GEWICHT_3M", "FC_GEWICHT_6M", "FC_GEWICHT_GES", "KAL_FAKTOR_24_12", "KAL_FAKTOR_31_12", _
             "FC_SAISON_DAEMPFUNG", "TREND_SCHWELLE", "BURN_MIN_ZEIT_PCT", "UNTERAUSSCH_MIN_ZEIT_PCT", _
             "IMPORT_FEHLERQUOTE_MAX"
            If x < 0 Or x > 1 Then CheckRange = modText.T("KF_ERR_BEREICH", k, "0", "1")
        Case "VERL_HINWEIS_FC_QUOTE"
            If x < 0 Or x > 2 Then CheckRange = modText.T("KF_ERR_BEREICH", k, "0", "2")
        Case "STD_JE_PT_DEFAULT"
            If x <= 0 Or x > 24 Then CheckRange = modText.T("KF_ERR_BEREICH", k, "0,01", "24")
        Case "FC_MIN_MONATE_IST", "AUFBEWAHRUNG_MONATE_EINZEL"
            If x < 1 Or x <> Int(x) Then CheckRange = modText.T("KF_ERR_GANZZAHL", k, "1")
        Case "SICHERUNG_ANZAHL", "BESCHAFF_VORLAUF_TAGE"
            If x < 0 Or x <> Int(x) Then CheckRange = modText.T("KF_ERR_GANZZAHL", k, "0")
        Case "LOG_MAX_ZEILEN"
            If x < 100 Or x <> Int(x) Then CheckRange = modText.T("KF_ERR_GANZZAHL", k, "100")
        Case "SPERRE_MAX_STUNDEN"
            If x <= 0 Then CheckRange = modText.T("KF_ERR_BEREICH", k, "0,01", "999")
        Case Else
            If x < 0 Then CheckRange = modText.T("KF_ERR_NEGATIV", k)
    End Select
End Function

' Textparameter mit festen Werten
Private Function CheckText(ByVal k As String, ByVal text As String, ByRef wert As Variant) As String
    Dim ok As Boolean, x As Variant
    Select Case k
        Case "DATENSTAND_MANUELL"
            If Len(text) = 0 Then
                wert = Empty
            Else
                x = modUI.ParseUserDate(text, ok)
                If Not ok Or IsEmpty(x) Then CheckText = modText.T("KF_ERR_DATUM", k) Else wert = x
            End If
        Case "BUNDESLAND"
            Select Case UCase$(text)
                Case "BW", "BY", "BE", "BB", "HB", "HH", "HE", "MV", "NI", "NW", "RP", "SL", "SN", "ST", "SH", "TH"
                    wert = UCase$(text)
                Case Else
                    CheckText = modText.T("KF_ERR_BUNDESLAND", text)
            End Select
        Case "CSV_CHARSET"
            Select Case LCase$(text)
                Case "utf-8", "windows-1252": wert = LCase$(text)
                Case Else: CheckText = modText.T("KF_ERR_WERTE", k, "utf-8, windows-1252")
            End Select
        Case "CSV_TRENNZEICHEN"
            If Len(text) <> 1 Then CheckText = modText.T("KF_ERR_TRENNZEICHEN") Else wert = text
        Case Else
            If Len(text) = 0 Then wert = Empty Else wert = text
    End Select
End Function

' Pruefung ueber mehrere Parameter: werte = Schluessel -> Wert (gespeicherte Werte mit offenen Aenderungen)
Public Function ValidateParameter(ByVal werte As Object) As Collection
    Dim errs As Collection, s As Double, k As Variant
    Set errs = New Collection
    If werte.Exists("FC_GEWICHT_3M") And werte.Exists("FC_GEWICHT_6M") And werte.Exists("FC_GEWICHT_GES") Then
        For Each k In Array("FC_GEWICHT_3M", "FC_GEWICHT_6M", "FC_GEWICHT_GES")
            If modMaint.IsNumberValue(werte(k)) Then s = s + CDbl(werte(k))
        Next k
        If Abs(s - 1) > EPS Then errs.Add modText.T("KF_ERR_GEWICHTE", modUI.FormatUserNumber(s, 4))
    End If
    Set ValidateParameter = errs
End Function

' Parameter: Collection von Array(Schluessel, Wert, Typ, Beschreibung) in Tabellenreihenfolge
Public Function LoadParameter() As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_CONFIG
    tb.Load
    For r = 1 To tb.RowCount
        If Len(Trim$(CStr(tb.Value(r, COL_SCHLUESSEL)))) > 0 Then
            res.Add Array(Trim$(CStr(tb.Value(r, COL_SCHLUESSEL))), tb.Value(r, COL_WERT), _
                          UCase$(Trim$(CStr(tb.Value(r, COL_TYP)))), CStr(tb.Value(r, COL_BESCHREIBUNG)))
        End If
    Next r
    Set LoadParameter = res
End Function

' Anzeige fuer die Liste (2D, 0-basiert): Schluessel, Wert (offene Aenderung mit *), Beschreibung
Public Function ParameterListe(ByVal params As Collection, ByVal offen As Object) As Variant
    Dim a() As Variant, i As Long, p As Variant
    If params.Count = 0 Then Exit Function
    ReDim a(0 To params.Count - 1, 0 To 2)
    For Each p In params
        a(i, 0) = p(0)
        If offen.Exists(p(0)) Then
            a(i, 1) = "* " & DisplayValue(offen(p(0)), CStr(p(2)))
        Else
            a(i, 1) = DisplayValue(p(1), CStr(p(2)))
        End If
        a(i, 2) = p(3)
        i = i + 1
    Next p
    ParameterListe = a
End Function

' Wert als Text fuer Anzeige und Eingabefeld (landesueblich)
Public Function DisplayValue(ByVal v As Variant, ByVal typ As String) As String
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        DisplayValue = modUI.FormatUserDate(v)
    ElseIf VarType(v) = vbBoolean Then
        If v Then DisplayValue = modText.T("LST_JA") Else DisplayValue = modText.T("LST_NEIN")
    ElseIf UCase$(typ) = TYP_BOOL Then
        If IsTrueText(v) Then DisplayValue = modText.T("LST_JA") Else DisplayValue = modText.T("LST_NEIN")
    ElseIf IsNumeric(v) And VarType(v) <> vbString Then
        DisplayValue = NumText(CDbl(v))
    Else
        DisplayValue = CStr(v)
    End If
End Function

Private Function IsTrueText(ByVal v As Variant) As Boolean
    Select Case UCase$(Trim$(CStr(v)))
        Case "TRUE", "WAHR", "JA", "X", "1": IsTrueText = True
    End Select
End Function

' Zahl mit so vielen Nachkommastellen wie noetig (hoechstens 6), ohne Tausenderpunkte
Private Function NumText(ByVal x As Double) As String
    Dim d As Long
    For d = 0 To 6
        If Abs(Round(x, d) - x) < 0.0000000001 Then Exit For
    Next d
    If d > 6 Then d = 6
    If d = 0 Then
        NumText = Format$(x, "0")
    Else
        NumText = Format$(x, "0." & String$(d, "0"))
    End If
End Function

' Speichert offene Parameteraenderungen (Schluessel -> neuer Wert); Fehler -> nichts gespeichert
Public Function SaveParameter(ByVal offen As Object) As Collection
    Dim errs As Collection, werte As Object, p As Variant, tb As clsTable, rec As Object, k As Variant
    Dim kal As Boolean
    Set werte = CreateObject("Scripting.Dictionary")
    werte.CompareMode = vbTextCompare
    For Each p In LoadParameter()
        werte(p(0)) = p(1)
    Next p
    Set errs = New Collection
    For Each k In offen.Keys
        If Not werte.Exists(k) Then
            errs.Add modText.T("ERR_CONFIG_FEHLT", CStr(k))
        ElseIf Not IsEditable(CStr(k)) Then
            errs.Add modText.T("KF_ERR_NICHT_AENDERBAR", CStr(k))
        Else
            werte(k) = offen(k)
        End If
    Next k
    If errs.Count = 0 Then Set errs = ValidateParameter(werte)
    If errs.Count > 0 Or offen.Count = 0 Then
        Set SaveParameter = errs
        Exit Function
    End If

    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_CONFIG
    tb.Load
    tb.BuildIndex COL_SCHLUESSEL
    For Each k In offen.Keys
        Set rec = modMaint.NewRecord()
        rec(COL_SCHLUESSEL) = CStr(k)
        rec(COL_WERT) = offen(k)
        modMaint.SaveRecord tb, T_CONFIG, Array(COL_SCHLUESSEL), rec, modMaint.QUELLE_FORM
        Select Case UCase$(CStr(k))
            Case "BUNDESLAND", "KAL_FAKTOR_24_12", "KAL_FAKTOR_31_12": kal = True
        End Select
    Next k
    tb.Flush
    modMaint.CommitChanges
    modConfig.Reload
    If kal Then
        ' Feiertage des (neuen) Bundeslands ergaenzen; vorhandene Zeilen bleiben unveraendert
        modCalendar.EnsureHolidays Year(Date) - 3, Year(Date) + 5
        SetHalbtagFaktoren offen
        modCalendar.Reset
    End If
    modApp.EndBulk
    modLog.LogInfo "modKonfiguration", "SaveParameter", offen.Count & " Parameter geaendert"
    Set SaveParameter = errs
End Function

' Geaenderte Faktoren fuer 24.12./31.12. auch in die vorhandenen Feiertagszeilen uebernehmen
' (EnsureHolidays ergaenzt nur fehlende Zeilen; der Kalender liest den Faktor aus tbl_Feiertag)
Private Sub SetHalbtagFaktoren(ByVal offen As Object)
    Dim tb As clsTable, r As Long, d As Variant, tag As Long, n As Long
    If Not offen.Exists("KAL_FAKTOR_24_12") And Not offen.Exists("KAL_FAKTOR_31_12") Then Exit Sub
    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    For r = 1 To tb.RowCount
        d = tb.Value(r, COL_DATUM)
        If IsDate(d) Then
            If Month(CDate(d)) = 12 Then
                tag = Day(CDate(d))
                If tag = 24 And offen.Exists("KAL_FAKTOR_24_12") Then
                    tb.SetValue r, COL_FAKTOR, CDbl(offen("KAL_FAKTOR_24_12"))
                    n = n + 1
                ElseIf tag = 31 And offen.Exists("KAL_FAKTOR_31_12") Then
                    tb.SetValue r, COL_FAKTOR, CDbl(offen("KAL_FAKTOR_31_12"))
                    n = n + 1
                End If
            End If
        End If
    Next r
    If n > 0 Then tb.Flush
End Sub

'------------------------------------------------------------------------------
' Schwellwerte
'------------------------------------------------------------------------------

Public Function SchwelleKey(ByVal indikator As String, ByVal art As String) As String
    SchwelleKey = UCase$(Trim$(indikator)) & "|" & UCase$(Trim$(art))
End Function

' Eingabe einer Schwellwertzeile pruefen; wert = Array(AKTIV, GELB_AB, ROT_AB) (leere Schwelle = Empty).
' Regeln: Zahlen oder leer; aktiv nur mit mindestens einer Schwelle; Reihenfolge passend zur RICHTUNG
' (>=, >: Gelb <= Rot; <=, <: Gelb >= Rot).
Public Function ParseSchwelle(ByVal aktiv As Boolean, ByVal gelbText As String, ByVal rotText As String, _
                              ByVal richtung As String, ByRef wert As Variant) As String
    Dim ok As Boolean, g As Variant, r As Variant
    wert = Empty
    g = modUI.ParseUserNumber(gelbText, ok)
    If Not ok Then
        ParseSchwelle = modText.T("KF_ERR_SCHWELLE_ZAHL", modText.T("KF_GELB"))
        Exit Function
    End If
    r = modUI.ParseUserNumber(rotText, ok)
    If Not ok Then
        ParseSchwelle = modText.T("KF_ERR_SCHWELLE_ZAHL", modText.T("KF_ROT"))
        Exit Function
    End If
    If aktiv And IsEmpty(g) And IsEmpty(r) Then
        ParseSchwelle = modText.T("KF_ERR_SCHWELLE_LEER")
        Exit Function
    End If
    If Not IsEmpty(g) And Not IsEmpty(r) Then
        Select Case Trim$(richtung)
            Case ">=", ">"
                If g > r Then ParseSchwelle = modText.T("KF_ERR_SCHWELLE_FOLGE", richtung, modText.T("KF_KLEINER"))
            Case "<=", "<"
                If g < r Then ParseSchwelle = modText.T("KF_ERR_SCHWELLE_FOLGE", richtung, modText.T("KF_GROESSER"))
        End Select
        If Len(ParseSchwelle) > 0 Then Exit Function
    End If
    wert = Array(aktiv, g, r)
End Function

' Schwellwerte: Collection von Array(Indikator, Art, Aktiv, Gelb, Rot, Richtung, Beschreibung)
Public Function LoadSchwellen() As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_SCHWELLWERT
    tb.Load
    For r = 1 To tb.RowCount
        res.Add Array(CStr(tb.Value(r, COL_INDIKATOR)), CStr(tb.Value(r, COL_GILT_FUER_ART)), _
                      (tb.Value(r, COL_AKTIV) = True), tb.Value(r, COL_GELB_AB), tb.Value(r, COL_ROT_AB), _
                      CStr(tb.Value(r, COL_RICHTUNG)), CStr(tb.Value(r, COL_BESCHREIBUNG)))
    Next r
    Set LoadSchwellen = res
End Function

' Anzeige (2D, 0-basiert): Indikator, Art, Aktiv, Gelb, Rot, Richtung, Beschreibung; offene Aenderung mit *
Public Function SchwellenListe(ByVal schwellen As Collection, ByVal offen As Object) As Variant
    Dim a() As Variant, i As Long, s As Variant, w As Variant, key As String, mark As String
    If schwellen.Count = 0 Then Exit Function
    ReDim a(0 To schwellen.Count - 1, 0 To 6)
    For Each s In schwellen
        key = SchwelleKey(CStr(s(0)), CStr(s(1)))
        If offen.Exists(key) Then
            w = offen(key)
            mark = "* "
        Else
            w = Array(s(2), s(3), s(4))
            mark = ""
        End If
        a(i, 0) = mark & s(0)
        a(i, 1) = s(1)
        a(i, 2) = DisplayValue(CBool(w(0)), TYP_BOOL)
        a(i, 3) = DisplayValue(w(1), TYP_NUM)
        a(i, 4) = DisplayValue(w(2), TYP_NUM)
        a(i, 5) = s(5)
        a(i, 6) = s(6)
        i = i + 1
    Next s
    SchwellenListe = a
End Function

' Speichert offene Schwellwertaenderungen (SchwelleKey -> Array(Aktiv, Gelb, Rot))
Public Function SaveSchwellen(ByVal offen As Object) As Collection
    Dim errs As Collection, tb As clsTable, k As Variant, rec As Object, p As Variant, w As Variant
    Set errs = New Collection
    If offen.Count = 0 Then
        Set SaveSchwellen = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_SCHWELLWERT
    tb.Load
    tb.BuildIndex COL_INDIKATOR, COL_GILT_FUER_ART
    For Each k In offen.Keys
        p = Split(CStr(k), "|")
        w = offen(k)
        If tb.FindRow(CStr(p(0)), CStr(p(1))) = 0 Then
            errs.Add modText.T("KF_ERR_SCHWELLE_FEHLT", CStr(k))
        Else
            Set rec = modMaint.NewRecord()
            rec(COL_INDIKATOR) = CStr(p(0))
            rec(COL_GILT_FUER_ART) = CStr(p(1))
            rec(COL_AKTIV) = CBool(w(0))
            rec(COL_GELB_AB) = w(1)
            rec(COL_ROT_AB) = w(2)
            modMaint.SaveRecord tb, T_SCHWELLWERT, Array(COL_INDIKATOR, COL_GILT_FUER_ART), rec, modMaint.QUELLE_FORM
        End If
    Next k
    If errs.Count = 0 Then
        tb.Flush
        modMaint.CommitChanges
        modLog.LogInfo "modKonfiguration", "SaveSchwellen", offen.Count & " Schwellwerte geaendert"
    Else
        modMaint.DiscardChanges
    End If
    modApp.EndBulk
    Set SaveSchwellen = errs
End Function

'------------------------------------------------------------------------------
' Saisonfaktoren (docs Kap. 13.11; Spezifikation tools/reference_saison.py)
'------------------------------------------------------------------------------

' obs: Collection von Array(VERTRAG_ID, PERIODE, PT, AT). Rueckgabe Array(gueltig, roh(1..12), s(1..12), anz(1..12)).
' Nur Beobachtungen mit AT >= 10; gueltig, wenn jeder Kalendermonat >= minObs Beobachtungen hat.
Public Function SaisonFaktoren(ByVal obs As Collection, ByVal lam As Double, Optional ByVal minObs As Long = 20) As Variant
    Dim sums As Object, o As Variant, a As Variant, k As Long, num(1 To 12) As Double, den(1 To 12) As Double
    Dim anz(1 To 12) As Long, roh(1 To 12) As Double, s(1 To 12) As Double, rg As Double, mittel As Double
    Dim gueltig As Boolean
    Set sums = CreateObject("Scripting.Dictionary")
    For Each o In obs
        If o(3) >= 10 Then
            If sums.Exists(CStr(o(0))) Then a = sums(CStr(o(0))) Else a = Array(0#, 0#)
            a(0) = a(0) + o(2)
            a(1) = a(1) + o(3)
            sums(CStr(o(0))) = a
        End If
    Next o
    For Each o In obs
        If o(3) >= 10 Then
            a = sums(CStr(o(0)))
            If a(1) > 0 Then rg = a(0) / a(1) Else rg = 0
            If rg > 0 Then
                k = CLng(o(1)) Mod 100
                num(k) = num(k) + (o(2) / o(3)) / rg * o(3)
                den(k) = den(k) + o(3)
                anz(k) = anz(k) + 1
            End If
        End If
    Next o
    gueltig = True
    For k = 1 To 12
        If anz(k) < minObs Then gueltig = False
    Next k
    If gueltig Then
        For k = 1 To 12
            roh(k) = num(k) / den(k)
            mittel = mittel + roh(k) / 12
        Next k
        For k = 1 To 12
            s(k) = 1 + lam * (roh(k) / mittel - 1)
        Next k
    End If
    SaisonFaktoren = Array(gueltig, roh, s, anz)
End Function

' Beobachtungen der letzten 24 Monate bis zum Datenstand aus tbl_CATS_Monat (Vertraege mit Laufzeit)
Public Function SaisonBeobachtungen(ByVal D As Date) As Collection
    Dim tbM As clsTable, tbV As clsTable, r As Long, vs As Object, idx As Object, res As Collection
    Dim vid As String, per As Long, key As String, p0 As Long, pd As Long, i As Long, x As Variant, von As Date, bis As Date
    Set res = New Collection
    pd = Year(D) * 100 + Month(D)
    p0 = Year(DateAdd("m", -23, D)) * 100 + Month(DateAdd("m", -23, D))
    Set vs = CreateObject("Scripting.Dictionary")
    Set tbV = New clsTable
    tbV.Init T_VERTRAG
    tbV.Load
    For r = 1 To tbV.RowCount
        If VarType(tbV.Value(r, COL_START)) = vbDate And VarType(tbV.Value(r, COL_ENDE)) = vbDate Then
            vs(CStr(tbV.Value(r, COL_VERTRAG_ID))) = Array(tbV.Value(r, COL_START), tbV.Value(r, COL_ENDE))
        End If
    Next r
    ' PT je Vertrag und Periode summieren (ein Dictionary fuer alle Schluessel -> Position in arr)
    Set idx = CreateObject("Scripting.Dictionary")
    Dim arr() As Variant, n As Long
    ReDim arr(1 To 16)
    Set tbM = New clsTable
    tbM.Init T_CATS_MONAT
    tbM.Load
    For r = 1 To tbM.RowCount
        vid = CStr(tbM.Value(r, COL_VERTRAG_ID))
        If vs.Exists(vid) And modMaint.IsNumberValue(tbM.Value(r, COL_PERIODE)) Then
            per = CLng(tbM.Value(r, COL_PERIODE))
            If per >= p0 And per <= pd Then
                key = vid & "|" & per
                If Not idx.Exists(key) Then
                    n = n + 1
                    If n > UBound(arr) Then ReDim Preserve arr(1 To 2 * UBound(arr))
                    arr(n) = Array(vid, per, 0#, 0#)
                    idx.Add key, n
                End If
                i = idx(key)
                x = arr(i)
                If modMaint.IsNumberValue(tbM.Value(r, COL_PT)) Then x(2) = x(2) + CDbl(tbM.Value(r, COL_PT))
                arr(i) = x
            End If
        End If
    Next r
    For i = 1 To n
        x = arr(i)
        von = DateSerial(x(1) \ 100, x(1) Mod 100, 1)
        bis = DateSerial(x(1) \ 100, x(1) Mod 100 + 1, 0)
        If vs(CStr(x(0)))(0) > von Then von = vs(CStr(x(0)))(0)
        If vs(CStr(x(0)))(1) < bis Then bis = vs(CStr(x(0)))(1)
        If D < bis Then bis = D       ' angebrochener Monat des Datenstands
        If von <= bis Then x(3) = modCalendar.Arbeitstage(von, bis)
        res.Add x
    Next i
    Set SaisonBeobachtungen = res
End Function

' Berechnet FAKTOR_BERECHNET aus der Historie und setzt FAKTOR_AKTIV (manuell vor berechnet); Rueckgabe: Meldung
Public Function SaisonBerechnen() As String
    Dim res As Variant, k As Long, minAnz As Long, s As Variant, anz As Variant
    res = SaisonFaktoren(SaisonBeobachtungen(modCalc.CurrentDatenstand()), modConfig.GetNum("FC_SAISON_DAEMPFUNG", 0.5))
    anz = res(3)
    minAnz = anz(1)
    For k = 2 To 12
        If anz(k) < minAnz Then minAnz = anz(k)
    Next k
    If Not res(0) Then
        SaisonBerechnen = modText.T("KF_SAISON_ZU_WENIG", CStr(minAnz))
        Exit Function
    End If
    s = res(2)
    SaisonSchreiben s
    SaisonBerechnen = modText.T("KF_SAISON_BERECHNET", CStr(minAnz))
End Function

Private Sub SaisonSchreiben(ByVal s As Variant)
    Dim tb As clsTable, r As Long, k As Long, rec As Object
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_SAISON
    tb.Load
    tb.BuildIndex COL_MONAT
    For k = 1 To 12
        Set rec = modMaint.NewRecord()
        rec(COL_MONAT) = k
        rec(COL_FAKTOR_BERECHNET) = Round(s(k), 4)
        r = tb.FindRow(k)
        If r > 0 Then
            rec(COL_FAKTOR_AKTIV) = AktivFaktor(tb.Value(r, COL_FAKTOR_MANUELL), rec(COL_FAKTOR_BERECHNET))
        Else
            rec(COL_FAKTOR_AKTIV) = rec(COL_FAKTOR_BERECHNET)
        End If
        modMaint.SaveRecord tb, T_SAISON, Array(COL_MONAT), rec, modMaint.QUELLE_FORM
    Next k
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

Private Function AktivFaktor(ByVal manuell As Variant, ByVal berechnet As Variant) As Double
    If modMaint.IsNumberValue(manuell) Then
        AktivFaktor = CDbl(manuell)
    ElseIf modMaint.IsNumberValue(berechnet) Then
        AktivFaktor = CDbl(berechnet)
    Else
        AktivFaktor = 1
    End If
End Function

' Manuellen Faktor setzen (leer = berechneten verwenden); 0,3 .. 2
Public Function SaisonManuell(ByVal monat As Long, ByVal text As String) As Collection
    Dim errs As Collection, ok As Boolean, w As Variant, tb As clsTable, r As Long, rec As Object
    Set errs = New Collection
    w = modUI.ParseUserNumber(text, ok)
    If Not ok Then
        errs.Add modText.T("KF_ERR_ZAHL", modText.T("KF_SAISON_FAKTOR"))
    ElseIf Not IsEmpty(w) Then
        If w < 0.3 Or w > 2 Then errs.Add modText.T("KF_ERR_BEREICH", modText.T("KF_SAISON_FAKTOR"), "0,3", "2")
    End If
    If monat < 1 Or monat > 12 Then errs.Add modText.T("KF_ERR_BEREICH", modText.T("KF_SAISON_MONAT"), "1", "12")
    If errs.Count > 0 Then
        Set SaisonManuell = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_SAISON
    tb.Load
    tb.BuildIndex COL_MONAT
    r = tb.FindRow(monat)
    Set rec = modMaint.NewRecord()
    rec(COL_MONAT) = monat
    rec(COL_FAKTOR_MANUELL) = w
    If r > 0 Then
        rec(COL_FAKTOR_AKTIV) = AktivFaktor(w, tb.Value(r, COL_FAKTOR_BERECHNET))
    Else
        rec(COL_FAKTOR_AKTIV) = AktivFaktor(w, Empty)
    End If
    modMaint.SaveRecord tb, T_SAISON, Array(COL_MONAT), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    Set SaisonManuell = errs
End Function

' Anzeige (2D, 0-basiert): Monat, Manuell, Berechnet, Aktiv
Public Function SaisonListe() As Variant
    Dim tb As clsTable, r As Long, a() As Variant, k As Long
    ReDim a(0 To 11, 0 To 3)
    For k = 1 To 12
        a(k - 1, 0) = CStr(k) & " - " & Format$(DateSerial(2000, k, 1), "mmmm")
    Next k
    Set tb = New clsTable
    tb.Init T_SAISON
    tb.Load
    For r = 1 To tb.RowCount
        If modMaint.IsNumberValue(tb.Value(r, COL_MONAT)) Then
            k = CLng(tb.Value(r, COL_MONAT))
            If k >= 1 And k <= 12 Then
                a(k - 1, 1) = DisplayValue(tb.Value(r, COL_FAKTOR_MANUELL), TYP_NUM)
                a(k - 1, 2) = DisplayValue(tb.Value(r, COL_FAKTOR_BERECHNET), TYP_NUM)
                a(k - 1, 3) = DisplayValue(tb.Value(r, COL_FAKTOR_AKTIV), TYP_NUM)
            End If
        End If
    Next r
    SaisonListe = a
End Function

'------------------------------------------------------------------------------
' Feiertage (tbl_Feiertag)
'------------------------------------------------------------------------------

' Feiertage eines Jahres fuer das eingestellte Bundesland und ALLE (2D, 0-basiert): Datum, Bezeichnung, Faktor, Land
Public Function FeiertageListe(ByVal jahr As Long) As Variant
    Dim tb As clsTable, r As Long, land As String, c As Collection, a() As Variant, i As Long, x As Variant, d As Variant
    land = UCase$(Trim$(modConfig.GetText("BUNDESLAND", "NW")))
    Set c = New Collection
    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    For r = 1 To tb.RowCount
        d = tb.Value(r, COL_DATUM)
        If IsDate(d) Then
            If Year(CDate(d)) = jahr Then
                If UCase$(CStr(tb.Value(r, COL_BUNDESLAND))) = land Or UCase$(CStr(tb.Value(r, COL_BUNDESLAND))) = "ALLE" Then
                    InsertSorted c, Array(CDate(d), CStr(tb.Value(r, COL_BEZEICHNUNG)), tb.Value(r, COL_FAKTOR), _
                                          CStr(tb.Value(r, COL_BUNDESLAND)))
                End If
            End If
        End If
    Next r
    If c.Count = 0 Then Exit Function
    ReDim a(0 To c.Count - 1, 0 To 3)
    For Each x In c
        a(i, 0) = modUI.FormatUserDate(x(0))
        a(i, 1) = x(1)
        a(i, 2) = DisplayValue(x(2), TYP_NUM)
        a(i, 3) = x(3)
        i = i + 1
    Next x
    FeiertageListe = a
End Function

Private Sub InsertSorted(ByVal c As Collection, ByVal item As Variant)
    Dim i As Long
    For i = 1 To c.Count
        If item(0) < c(i)(0) Then
            c.Add item, Before:=i
            Exit Sub
        End If
    Next i
    c.Add item
End Sub

' Fehlende Feiertage eines Jahres erzeugen; Rueckgabe: Anzahl neuer Zeilen
Public Function FeiertageErzeugen(ByVal jahr As Long) As Long
    modApp.BeginBulk
    FeiertageErzeugen = modCalendar.EnsureHolidays(jahr, jahr)
    modCalendar.Reset
    modApp.EndBulk
End Function

' Zusaetzlichen (z. B. betrieblichen) freien Tag fuer das eingestellte Bundesland eintragen
Public Function FeiertagHinzu(ByVal datumText As String, ByVal bezeichnung As String, ByVal faktorText As String) As Collection
    Dim errs As Collection, ok As Boolean, d As Variant, f As Variant, tb As clsTable, rec As Object, land As String
    Set errs = New Collection
    d = modUI.ParseUserDate(datumText, ok)
    If Not ok Or IsEmpty(d) Then errs.Add modText.T("KF_ERR_DATUM", modText.T("KF_FT_DATUM"))
    If Len(Trim$(bezeichnung)) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("KF_FT_BEZEICHNUNG"))
    f = modUI.ParseUserNumber(faktorText, ok)
    If Not ok Or IsEmpty(f) Then
        errs.Add modText.T("KF_ERR_ZAHL", modText.T("KF_FT_FAKTOR"))
    ElseIf f <= 0 Or f > 1 Then
        errs.Add modText.T("KF_ERR_BEREICH", modText.T("KF_FT_FAKTOR"), "0,01", "1")
    End If
    If errs.Count > 0 Then
        Set FeiertagHinzu = errs
        Exit Function
    End If
    land = UCase$(Trim$(modConfig.GetText("BUNDESLAND", "NW")))
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    tb.BuildIndex COL_DATUM, COL_BUNDESLAND
    Set rec = modMaint.NewRecord()
    rec(COL_DATUM) = CDate(d)
    rec(COL_BUNDESLAND) = land
    rec(COL_BEZEICHNUNG) = Trim$(bezeichnung)
    rec(COL_FAKTOR) = CDbl(f)
    modMaint.SaveRecord tb, T_FEIERTAG, Array(COL_DATUM, COL_BUNDESLAND), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modCalendar.Reset
    modApp.EndBulk
    Set FeiertagHinzu = errs
End Function

Public Sub FeiertagEntfernen(ByVal datumText As String, ByVal land As String)
    Dim ok As Boolean, d As Variant, tb As clsTable, r As Long, x As Variant
    d = modUI.ParseUserDate(datumText, ok)
    If Not ok Or IsEmpty(d) Then Exit Sub
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    For r = tb.RowCount To 1 Step -1
        x = tb.Value(r, COL_DATUM)
        If IsDate(x) Then
            If CDate(x) = CDate(d) And UCase$(CStr(tb.Value(r, COL_BUNDESLAND))) = UCase$(land) Then
                modMaint.DeleteRecord tb, T_FEIERTAG, r, modUI.FormatUserDate(d) & " / " & land, modMaint.QUELLE_FORM
            End If
        End If
    Next r
    tb.Flush
    modMaint.CommitChanges
    modCalendar.Reset
    modApp.EndBulk
End Sub
