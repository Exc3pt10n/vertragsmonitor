Attribute VB_Name = "modCalendar"
'==============================================================================
' modCalendar - Arbeitstagskalender, Feiertage, Perioden (docs Kap. 15.2)
'
' Arbeitstage(von, bis) = Summe ueber Mo-Fr von (1 - Feiertagsfaktor).
' Feiertagsfaktor: 1 = ganzer Tag frei, 0.5 = halber Tag; mehrere Eintraege an
' einem Tag -> groesster Faktor. Spezifikation und Golden Files:
' tools/reference_calendar.py.
'
' Datenquelle:
'   - Normalbetrieb: tbl_Feiertag (Zeilen mit BUNDESLAND = ALLE oder = Config BUNDESLAND)
'   - Tests: InitGenerated "NW" -> Feiertage direkt aus dem Regelwerk (ohne Tabelle)
' Nach Aenderungen an tbl_Feiertag oder BUNDESLAND: Reset aufrufen.
'
' Perioden: Long JJJJMM (z. B. 202612).
'==============================================================================
Option Explicit

Private mInit As Boolean
Private mGenerated As Boolean
Private mLand As String
Private mF24 As Double
Private mF31 As Double
Private mFactors As Object      ' CLng(Datum) -> Faktor
Private mYearsGen As Object     ' Jahr -> True (nur im generierten Modus)
Private mCum As Object          ' Jahr -> Array(0..Tage) kumulierte Arbeitstage
Private mCacheYear As Long      ' zuletzt benutztes Jahr (0 = keins) - erspart das Kopieren des Arrays je Aufruf
Private mCacheArr() As Double

'------------------------------------------------------------------------------
' Initialisierung
'------------------------------------------------------------------------------

Public Sub Reset()
    mCacheYear = 0
    mInit = False
    mGenerated = False
    Set mFactors = Nothing
    Set mYearsGen = Nothing
    Set mCum = Nothing
End Sub

' Feiertage aus tbl_Feiertag laden.
Public Sub InitFromTable()
    Dim tb As clsTable, r As Long, cD As Long, cL As Long, cF As Long
    Dim land As String, d As Variant, f As Double, k As Long

    Reset
    mLand = UCase$(Trim$(modConfig.GetText("BUNDESLAND", "NW")))
    Set mFactors = CreateObject("Scripting.Dictionary")
    Set mCum = CreateObject("Scripting.Dictionary")
    mCacheYear = 0

    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    cD = tb.ColIndex(COL_DATUM)
    cL = tb.ColIndex(COL_BUNDESLAND)
    cF = tb.ColIndex(COL_FAKTOR)
    For r = 1 To tb.RowCount
        land = UCase$(Trim$(CStr(tb.ValueAt(r, cL))))
        If land = "ALLE" Or land = mLand Then
            d = tb.ValueAt(r, cD)
            If IsDate(d) Then
                f = 1
                If IsNumeric(tb.ValueAt(r, cF)) And Not IsEmpty(tb.ValueAt(r, cF)) Then f = CDbl(tb.ValueAt(r, cF))
                k = CLng(Int(CDate(d)))
                If mFactors.Exists(k) Then
                    If f > mFactors(k) Then mFactors(k) = f
                Else
                    mFactors.Add k, f
                End If
            End If
        End If
    Next r
    mGenerated = False
    mInit = True
End Sub

' Feiertage direkt aus dem Regelwerk (fuer Tests, unabhaengig von der Tabelle).
Public Sub InitGenerated(ByVal land As String, Optional ByVal faktor24 As Double = 0.5, _
                         Optional ByVal faktor31 As Double = 0.5)
    Reset
    mLand = UCase$(Trim$(land))
    mF24 = faktor24
    mF31 = faktor31
    Set mFactors = CreateObject("Scripting.Dictionary")
    Set mYearsGen = CreateObject("Scripting.Dictionary")
    Set mCum = CreateObject("Scripting.Dictionary")
    mCacheYear = 0
    mGenerated = True
    mInit = True
End Sub

Private Sub EnsureInit()
    If Not mInit Then InitFromTable
End Sub

Private Sub EnsureYear(ByVal y As Long)
    Dim h As Collection, e As Variant, k As Long
    If Not mGenerated Then Exit Sub
    If mYearsGen.Exists(y) Then Exit Sub
    Set h = Holidays(y, mLand, mF24, mF31)
    For Each e In h
        k = CLng(e(0))
        If mFactors.Exists(k) Then
            If e(2) > mFactors(k) Then mFactors(k) = e(2)
        Else
            mFactors.Add k, e(2)
        End If
    Next e
    mYearsGen.Add y, True
End Sub

'------------------------------------------------------------------------------
' Regelwerk Feiertage
'------------------------------------------------------------------------------

' Ostersonntag (gregorianisch, anonymer Algorithmus nach Meeus).
Public Function EasterSunday(ByVal y As Long) As Date
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, f As Long, g As Long
    Dim h As Long, i As Long, k As Long, l As Long, m As Long, mo As Long, dy As Long
    a = y Mod 19
    b = y \ 100
    c = y Mod 100
    d = b \ 4
    e = b Mod 4
    f = (b + 8) \ 25
    g = (b - f + 1) \ 3
    h = (19 * a + b - d - g + 15) Mod 30
    i = c \ 4
    k = c Mod 4
    l = (32 + 2 * e + 2 * i - h - k) Mod 7
    m = (a + 11 * h + 22 * l) \ 451
    mo = (h + l - 7 * m + 114) \ 31
    dy = ((h + l - 7 * m + 114) Mod 31) + 1
    EasterSunday = DateSerial(y, mo, dy)
End Function

' Buss- und Bettag: Mittwoch vor dem 23. November.
Public Function BussUndBettag(ByVal y As Long) As Date
    Dim d As Date
    d = DateSerial(y, 11, 22)
    Do While Weekday(d, vbMonday) <> 3
        d = d - 1
    Loop
    BussUndBettag = d
End Function

' Feiertage eines Jahres fuer ein Bundesland.
' Elemente: Array(Datum, Code, Faktor, Bundesweit As Boolean). Code = Textschluessel (FT_...).
Public Function Holidays(ByVal y As Long, ByVal land As String, _
                         Optional ByVal faktor24 As Double = 0.5, Optional ByVal faktor31 As Double = 0.5) As Collection
    Dim res As Collection, e As Date, ref As String, reform As String
    Set res = New Collection
    land = UCase$(Trim$(land))
    e = EasterSunday(y)

    AddRule res, land, DateSerial(y, 1, 1), "FT_NEUJAHR", 1, ""
    AddRule res, land, DateSerial(y, 1, 6), "FT_DREIKOENIG", 1, ",BW,BY,ST,"
    ref = ""
    If y >= 2019 Then ref = ref & ",BE,"
    If y >= 2023 Then ref = ref & ",MV,"
    If Len(ref) > 0 Then AddRule res, land, DateSerial(y, 3, 8), "FT_FRAUENTAG", 1, ref
    AddRule res, land, e - 2, "FT_KARFREITAG", 1, ""
    AddRule res, land, e + 1, "FT_OSTERMONTAG", 1, ""
    AddRule res, land, DateSerial(y, 5, 1), "FT_TAG_DER_ARBEIT", 1, ""
    AddRule res, land, e + 39, "FT_HIMMELFAHRT", 1, ""
    AddRule res, land, e + 50, "FT_PFINGSTMONTAG", 1, ""
    AddRule res, land, e + 60, "FT_FRONLEICHNAM", 1, ",BW,BY,HE,NW,RP,SL,"
    AddRule res, land, DateSerial(y, 8, 15), "FT_MARIAE_HIMMELFAHRT", 1, ",SL,"
    If y >= 2019 Then AddRule res, land, DateSerial(y, 9, 20), "FT_WELTKINDERTAG", 1, ",TH,"
    AddRule res, land, DateSerial(y, 10, 3), "FT_DEUTSCHE_EINHEIT", 1, ""
    reform = ",BB,MV,SN,ST,TH,"
    If y >= 2018 Then reform = reform & "HB,HH,NI,SH,"
    AddRule res, land, DateSerial(y, 10, 31), "FT_REFORMATIONSTAG", 1, reform
    AddRule res, land, DateSerial(y, 11, 1), "FT_ALLERHEILIGEN", 1, ",BW,BY,NW,RP,SL,"
    AddRule res, land, BussUndBettag(y), "FT_BUSS_UND_BETTAG", 1, ",SN,"
    AddRule res, land, DateSerial(y, 12, 24), "FT_HEILIGABEND", faktor24, ""
    AddRule res, land, DateSerial(y, 12, 25), "FT_WEIHNACHTEN_1", 1, ""
    AddRule res, land, DateSerial(y, 12, 26), "FT_WEIHNACHTEN_2", 1, ""
    AddRule res, land, DateSerial(y, 12, 31), "FT_SILVESTER", faktor31, ""
    Set Holidays = res
End Function

' laender = "" -> bundesweit, sonst Liste ",BW,BY,"
Private Sub AddRule(ByVal res As Collection, ByVal land As String, ByVal d As Date, ByVal code As String, _
                    ByVal faktor As Double, ByVal laender As String)
    If faktor <= 0 Then Exit Sub
    If Len(laender) = 0 Then
        res.Add Array(d, code, faktor, True)
    ElseIf InStr(1, laender, "," & land & ",", vbTextCompare) > 0 Then
        res.Add Array(d, code, faktor, False)
    End If
End Sub

'------------------------------------------------------------------------------
' Arbeitstage
'------------------------------------------------------------------------------

' Anteil des Tages, der Feiertag ist (0..1); Wochenende wird hier nicht beruecksichtigt.
Public Function HolidayFactor(ByVal d As Date) As Double
    Dim k As Long
    EnsureInit
    EnsureYear Year(d)
    k = CLng(Int(d))
    If mFactors.Exists(k) Then HolidayFactor = mFactors(k)
End Function

' Arbeitsanteil eines Tages (0 am Wochenende, 1 - Feiertagsfaktor sonst).
Public Function WorkFactor(ByVal d As Date) As Double
    Dim w As Double
    If Weekday(d, vbMonday) <= 5 Then
        w = 1 - HolidayFactor(d)
        If w < 0 Then w = 0
    End If
    WorkFactor = w
End Function

' Arbeitstage im Zeitraum [von, bis] inklusive; 0 wenn bis < von.
Public Function Arbeitstage(ByVal von As Date, ByVal bis As Date) As Double
    Dim y1 As Long, y2 As Long, y As Long, total As Double
    von = Int(von)
    bis = Int(bis)
    If bis < von Then Exit Function
    y1 = Year(von)
    y2 = Year(bis)
    If y1 = y2 Then
        Arbeitstage = CumAt(y1, DayOfYear(bis)) - CumAt(y1, DayOfYear(von) - 1)
        Exit Function
    End If
    total = YearTotal(y1) - CumAt(y1, DayOfYear(von) - 1)
    For y = y1 + 1 To y2 - 1
        total = total + YearTotal(y)
    Next y
    total = total + CumAt(y2, DayOfYear(bis))
    Arbeitstage = total
End Function

Private Function DayOfYear(ByVal d As Date) As Long
    DayOfYear = CLng(d - DateSerial(Year(d), 1, 1)) + 1
End Function

Private Function CumArray(ByVal y As Long) As Variant
    Dim n As Long, i As Long, a() As Double, d0 As Date
    EnsureInit
    If mCum.Exists(y) Then
        CumArray = mCum(y)
        Exit Function
    End If
    d0 = DateSerial(y, 1, 1)
    n = CLng(DateSerial(y + 1, 1, 1) - d0)
    ReDim a(0 To n)
    For i = 1 To n
        a(i) = a(i - 1) + WorkFactor(d0 + i - 1)
    Next i
    mCum.Add y, a
    CumArray = a
End Function

' Kumulierte Arbeitstage bis Tag idx des Jahres. Das Jahresarray wird nur beim Jahreswechsel aus dem
' Dictionary kopiert (vorher bei jedem Aufruf zweimal - bei 100.000 Aufrufen spuerbar).
Private Function CumAt(ByVal y As Long, ByVal idx As Long) As Double
    UseYear y
    CumAt = mCacheArr(idx)
End Function

Private Function YearTotal(ByVal y As Long) As Double
    UseYear y
    YearTotal = mCacheArr(UBound(mCacheArr))
End Function

Private Sub UseYear(ByVal y As Long)
    Dim a As Variant, i As Long
    If y = mCacheYear And mInit Then Exit Sub
    a = CumArray(y)
    ReDim mCacheArr(LBound(a) To UBound(a))
    For i = LBound(a) To UBound(a)
        mCacheArr(i) = a(i)
    Next i
    mCacheYear = y
End Sub

'------------------------------------------------------------------------------
' Perioden (JJJJMM)
'------------------------------------------------------------------------------

Public Function Periode(ByVal d As Date) As Long
    Periode = Year(d) * 100 + Month(d)
End Function

Public Function PeriodeStart(ByVal p As Long) As Date
    PeriodeStart = DateSerial(p \ 100, p Mod 100, 1)
End Function

Public Function PeriodeEnde(ByVal p As Long) As Date
    PeriodeEnde = DateSerial(p \ 100, (p Mod 100) + 1, 0)
End Function

Public Function PeriodeAdd(ByVal p As Long, ByVal n As Long) As Long
    PeriodeAdd = Periode(DateSerial(p \ 100, (p Mod 100) + n, 1))
End Function

Public Function MonatsEnde(ByVal d As Date) As Date
    MonatsEnde = DateSerial(Year(d), Month(d) + 1, 0)
End Function

'------------------------------------------------------------------------------
' Pflege tbl_Feiertag
'------------------------------------------------------------------------------

' Ergaenzt fehlende Feiertage des konfigurierten Bundeslands; liefert die Anzahl neuer Zeilen.
' Vorhandene Zeilen (auch von Hand ergaenzte) bleiben unveraendert; doppelte Zeilen
' (gleiches Datum und Bundesland) werden entfernt, die erste bleibt (removed = Anzahl).
' Der Abgleich ist unabhaengig davon, ob Excel das Datum als Datum, Zahl oder Text liefert.
Public Function EnsureHolidays(ByVal fromYear As Long, ByVal toYear As Long, _
                               Optional ByVal tableName As String = "", Optional ByRef removed As Long) As Long
    Dim tb As clsTable, land As String, y As Long, h As Collection, e As Variant
    Dim r As Long, key As String, f24 As Double, f31 As Double, n As Long
    Dim seen As Object, cD As Long, cL As Long, k As String

    land = UCase$(Trim$(modConfig.GetText("BUNDESLAND", "NW")))
    f24 = modConfig.GetNum("KAL_FAKTOR_24_12", 0.5)
    f31 = modConfig.GetNum("KAL_FAKTOR_31_12", 0.5)
    If Len(tableName) = 0 Then tableName = T_FEIERTAG
    removed = 0

    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    cD = tb.ColIndex(COL_DATUM)
    cL = tb.ColIndex(COL_BUNDESLAND)
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    For r = 1 To tb.RowCount
        k = HolidayKey(tb.ValueAt(r, cD), tb.ValueAt(r, cL))
        If Len(k) > 0 Then
            If seen.Exists(k) Then
                tb.DeleteRow r
                removed = removed + 1
            Else
                seen.Add k, r
            End If
        End If
    Next r

    For y = fromYear To toYear
        Set h = Holidays(y, land, f24, f31)
        For Each e In h
            If e(3) Then key = "ALLE" Else key = land
            k = HolidayKey(e(0), key)
            If Not seen.Exists(k) Then
                r = tb.AddRow
                tb.SetValue r, COL_DATUM, e(0)
                tb.SetValue r, COL_BUNDESLAND, key
                tb.SetValue r, COL_BEZEICHNUNG, modText.T(CStr(e(1)))
                tb.SetValue r, COL_FAKTOR, e(2)
                seen.Add k, r
                n = n + 1
            End If
        Next e
    Next y
    If n > 0 Or removed > 0 Then tb.Flush
    Reset
    EnsureHolidays = n
End Function

' Schluessel "Tageszahl|LAND"; leer, wenn kein Datum erkennbar ist.
Private Function HolidayKey(ByVal d As Variant, ByVal land As Variant) As String
    Dim dt As Date
    If IsError(d) Or IsEmpty(d) Then Exit Function
    If VarType(d) = vbDate Then
        dt = d
    ElseIf VarType(d) <> vbString And IsNumeric(d) Then
        dt = CDate(Int(CDbl(d)))
    ElseIf Not modParse.TryParseDate(d, "", dt) Then
        Exit Function
    End If
    HolidayKey = CStr(CLng(Int(dt))) & "|" & UCase$(Trim$(CStr(land)))
End Function

' Diagnose: wie liefert Excel die erste DATUM-Zelle von tbl_Feiertag zurueck?
Public Function HolidayDateDiagnosis() As String
    Dim tb As clsTable, v As Variant
    Set tb = New clsTable
    tb.Init T_FEIERTAG
    tb.Load
    If tb.RowCount = 0 Then Exit Function
    v = tb.Value(1, COL_DATUM)
    HolidayDateDiagnosis = TypeName(v) & " / Format " & modData.Lo(T_FEIERTAG).DataBodyRange.Cells(1, 1).NumberFormat
End Function

' Admin-Makro (Alt+F8): Feiertage fuer drei Jahre zurueck bis fuenf Jahre voraus ergaenzen.
Public Sub Admin_FeiertageErzeugen()
    Dim n As Long, y0 As Long
    On Error GoTo EH
    y0 = Year(Date)
    modApp.BeginBulk
    n = EnsureHolidays(y0 - 3, y0 + 5)
    modApp.EndBulk
    MsgBox modText.T("KAL_FEIERTAGE_ERZEUGT", n, modConfig.GetText("BUNDESLAND", "NW"), y0 - 3, y0 + 5), _
           vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modCalendar", "Admin_FeiertageErzeugen"
End Sub
