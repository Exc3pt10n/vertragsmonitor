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
        Case "SCHEMA_VERSION": IsEditable = False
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
