Attribute VB_Name = "modCatsZuord"
'==============================================================================
' modCatsZuord - Zuordnung CATS-Buchung -> Vertrag (Regelkaskade R0-R5), Bewertung, Verdichtung
' Spezifikation und Erwartungswerte: tools/reference_cats.py (docs Kap. 12.4/12.5)
'
'   st = LoadState()                                ' Stammdaten aus den Tabellen
'   ci = ColumnIndex(Nothing)                        ' Spaltennamen -> Index im Buchungsarray
'   Assign data, n, ci, st, r4Aktiv, r5Auto          ' fuellt MA_ID, PROJEKT_ID, VERTRAG_ID, ZUORD_REGEL, PT, EUR, JAHR, MONAT
'   Set agg = Aggregate(data, n, ci, st)             ' Monatswerte je Vertrag/MA/Periode/Projekt
'
' Das Buchungsarray hat die Spalten von tbl_CATS (Reihenfolge der Tabelle) und darf weitere
' Spalten dahinter haben. Kein Tabellenzugriff ausser in LoadState (testbar mit BuildState).
'==============================================================================
Option Explicit

Public Const V_OFFEN As String = "OFFEN"
Public Const V_IGNORIEREN As String = "IGNORIEREN"
Public Const REGEL_OFFEN As String = "OFFEN"
Public Const REGEL_OFFEN_PERNR As String = "OFFEN_PERNR"
Public Const REGEL_MEHRDEUTIG As String = "OFFEN_MEHRDEUTIG"

'------------------------------------------------------------------------------
' Stammdaten
'------------------------------------------------------------------------------

Public Function LoadState() As Object
    Set LoadState = BuildState(RecordsOf(T_MITARBEITER), RecordsOf(T_VERTRAG), RecordsOf(T_ZUORDNUNG), _
                               RecordsOf(T_KONDITION), RecordsOf(T_KONTIERUNG), RecordsOf(T_CATS_OVERRIDE), _
                               modConfig.GetNum("STD_JE_PT_DEFAULT", 8))
End Function

' Tabellenzeilen als clsRow (kein Dictionary je Zeile)
Private Function RecordsOf(ByVal tableName As String) As Collection
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    Set RecordsOf = tb.RowObjects()
End Function

' Baut die Nachschlagetabellen aus Datensaetzen (Dictionary Spalte -> Wert).
Public Function BuildState(ByVal ma As Collection, ByVal vertrag As Collection, ByVal zuordnung As Collection, _
                           ByVal kondition As Collection, ByVal kontierung As Collection, _
                           ByVal override As Collection, ByVal stdDefault As Double) As Object
    Dim st As Object, rec As Object, k As String, vid As String, d As Object, prio As Double, e As String

    If stdDefault <= 0 Then stdDefault = 8
    Set st = NewDict()
    st.Add "STD", stdDefault
    st.Add "MA", NewDict()      ' PERNR (normalisiert) -> MA_ID
    st.Add "V", NewDict()       ' VERTRAG_ID -> Datensatz (nur nicht stornierte, nicht geloeschte)
    st.Add "EB", NewDict()      ' Bestellung/Position -> Collection VERTRAG_ID
    st.Add "EB0", NewDict()     ' Bestellung -> Collection VERTRAG_ID
    st.Add "ZU", NewDict()      ' MA_ID -> Collection Array(VERTRAG_ID, ab, bis)
    st.Add "KOND", NewDict()    ' VERTRAG_ID -> Collection Array(ab, bis, Tagessatz)
    st.Add "OV", NewDict()      ' PERNR -> Collection Array(Kontierung, ab, bis, Ziel)
    st.Add "MUSTER", New Collection
    st.Add "PROJ", NewDict()    ' Cache Kontierung -> Projekt

    Set d = st("MA")
    For Each rec In ma
        k = modParse.NormKey(rec.Item(COL_PERNR))
        If Len(k) > 0 And Not d.Exists(k) Then d.Add k, CStr(rec.Item(COL_MA_ID))
    Next rec

    Set d = st("V")
    For Each rec In vertrag
        If UCase$(CStr(rec.Item(COL_STATUS))) <> "STORNIERT" And Not IsFalse(rec, COL_AKTIV) Then
            vid = CStr(rec.Item(COL_VERTRAG_ID))
            If Len(vid) > 0 And Not d.Exists(vid) Then
                Set d(vid) = rec
                e = modParse.NormKey(rec.Item(COL_SAP_EBELN))
                If Len(e) > 0 Then
                    AddTo st("EB"), e & "/" & modParse.NormKey(rec.Item(COL_SAP_EBELP)), vid
                    AddTo st("EB0"), e, vid
                End If
            End If
        End If
    Next rec

    For Each rec In zuordnung
        vid = CStr(rec.Item(COL_VERTRAG_ID))
        If Not IsFalse(rec, COL_AKTIV) And st("V").Exists(vid) Then
            AddTo st("ZU"), CStr(rec.Item(COL_MA_ID)), Array(vid, DateOrEmpty(rec.Item(COL_GUELTIG_AB)), DateOrEmpty(rec.Item(COL_GUELTIG_BIS)))
        End If
    Next rec

    For Each rec In kondition
        If modMaint.IsNumberValue(rec.Item(COL_TAGESSATZ)) Then
            AddTo st("KOND"), CStr(rec.Item(COL_VERTRAG_ID)), _
                  Array(DateOrEmpty(rec.Item(COL_GUELTIG_AB)), DateOrEmpty(rec.Item(COL_GUELTIG_BIS)), CDbl(rec.Item(COL_TAGESSATZ)))
        End If
    Next rec

    For Each rec In kontierung
        prio = modProjekt.PRIO_DEFAULT
        If modMaint.IsNumberValue(rec.Item(COL_PRIORITAET)) Then prio = rec.Item(COL_PRIORITAET)
        st("MUSTER").Add Array(CStr(rec.Item(COL_KONTIERUNG)), CStr(rec.Item(COL_PROJEKT_ID)), prio)
    Next rec

    For Each rec In override
        k = modParse.NormKey(rec.Item(COL_PERNR))
        If Len(k) > 0 Then
            AddTo st("OV"), k, Array(Trim$(CStr(rec.Item(COL_KONTIERUNG))), DateOrEmpty(rec.Item(COL_GUELTIG_AB)), _
                                     DateOrEmpty(rec.Item(COL_GUELTIG_BIS)), CStr(rec.Item(COL_VERTRAG_ID)))
        End If
    Next rec

    Set BuildState = st
End Function

Private Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NewDict = d
End Function

Private Sub AddTo(ByVal d As Object, ByVal key As String, ByVal item As Variant)
    If Not d.Exists(key) Then d.Add key, New Collection
    d(key).Add item
End Sub

Private Function IsFalse(ByVal rec As Object, ByVal col As String) As Boolean
    If rec.Exists(col) Then
        If VarType(rec.Item(col)) = vbBoolean Then IsFalse = (rec.Item(col) = False)
    End If
End Function

Private Function DateOrEmpty(ByVal v As Variant) As Variant
    If VarType(v) = vbDate Then DateOrEmpty = v Else DateOrEmpty = Empty
End Function

Private Function InRange(ByVal d As Date, ByVal ab As Variant, ByVal bis As Variant) As Boolean
    InRange = True
    If Not IsEmpty(ab) Then
        If d < ab Then InRange = False
    End If
    If Not IsEmpty(bis) Then
        If d > bis Then InRange = False
    End If
End Function

'------------------------------------------------------------------------------
' Spalten
'------------------------------------------------------------------------------

' Spaltenname -> Index; tb = Nothing: Schemareihenfolge von tbl_CATS.
Public Function ColumnIndex(ByVal tb As clsTable) As Object
    Dim d As Object, cols As Variant, i As Long
    Set d = NewDict()
    If tb Is Nothing Then
        cols = TableColumns(T_CATS)
        For i = LBound(cols) To UBound(cols)
            d(CStr(cols(i))) = i - LBound(cols) + 1
        Next i
    Else
        For i = 1 To tb.ColCount
            d(tb.ColumnName(i)) = i
        Next i
    End If
    Set ColumnIndex = d
End Function

'------------------------------------------------------------------------------
' Regelkaskade
'------------------------------------------------------------------------------

' Ordnet die Zeilen 1..n zu und bewertet sie. r4: Regel R4 aktiv, r5: Mehrdeutigkeit aufloesen.
Public Sub Assign(ByRef data As Variant, ByVal n As Long, ByVal ci As Object, ByVal st As Object, _
                  ByVal r4 As Boolean, ByVal r5 As Boolean)
    Dim i As Long, vid As String, regel As String, cands As Collection, pending As Collection
    Dim cD As Long, cMa As Long, cProj As Long, cV As Long, cR As Long, cJ As Long, cM As Long, d As Date
    Dim cName As Long

    cD = ci.Item(COL_DATUM)
    cMa = ci.Item(COL_MA_ID)
    cProj = ci.Item(COL_PROJEKT_ID)
    cV = ci.Item(COL_VERTRAG_ID)
    cR = ci.Item(COL_ZUORD_REGEL)
    cJ = ci.Item(COL_JAHR)
    cM = ci.Item(COL_MONAT)
    If ci.Exists(COL_MA_NAME) Then cName = ci.Item(COL_MA_NAME)
    Set pending = New Collection

    For i = 1 To n
        d = data(i, cD)
        data(i, cProj) = ProjektFor(CStr(data(i, ci.Item(COL_KONTIERUNG))), st)
        data(i, cMa) = MaIdFor(data(i, ci.Item(COL_PERNR)), st)
        ' Name aus CATS nur fuer unbekannte Personalnummern aufbewahren (Datensparsamkeit)
        If cName > 0 And Len(data(i, cMa)) > 0 Then data(i, cName) = Empty
        Set cands = Nothing
        Cascade data, i, ci, st, r4, vid, regel, cands
        data(i, cV) = vid
        data(i, cR) = regel
        If r5 And Not cands Is Nothing Then pending.Add Array(CDbl(d), i, cands)
        ValueRow data, i, ci, st
        data(i, cJ) = Year(d)
        data(i, cM) = Month(d)
    Next i

    If pending.Count > 0 Then ResolveR5 data, n, ci, st, pending
End Sub

Private Function MaIdFor(ByVal pernr As Variant, ByVal st As Object) As String
    Dim k As String
    k = modParse.NormKey(pernr)
    If st("MA").Exists(k) Then MaIdFor = st("MA")(k)
End Function

Private Function ProjektFor(ByVal kont As String, ByVal st As Object) As String
    Dim c As Object
    kont = Trim$(kont)
    Set c = st("PROJ")
    If Not c.Exists(kont) Then c.Add kont, modProjekt.FindProjektForKontierung(kont, st("MUSTER"))
    ProjektFor = c(kont)
End Function

Private Sub Cascade(ByRef data As Variant, ByVal i As Long, ByVal ci As Object, ByVal st As Object, ByVal r4 As Boolean, _
                    ByRef vid As String, ByRef regel As String, ByRef cands As Collection)
    Dim pk As String, d As Date, kont As String, o As Variant, bestScore As Double, score As Double, found As Boolean
    Dim e As String, p As String, c As Collection, maId As String, all As Collection, z As Variant
    Dim lvl As Collection, proj As String, v As Object, stufe As Variant

    pk = modParse.NormKey(data(i, ci.Item(COL_PERNR)))
    d = data(i, ci.Item(COL_DATUM))
    kont = Trim$(CStr(data(i, ci.Item(COL_KONTIERUNG))))

    ' R0 manuelle Regel: mit Kontierung vor ohne, dann spaeteres Gueltig ab
    If st("OV").Exists(pk) Then
        For Each o In st("OV")(pk)
            If (Len(o(0)) = 0 Or StrComp(o(0), kont, vbTextCompare) = 0) And InRange(d, o(1), o(2)) Then
                score = IIf(Len(o(0)) > 0, 1000000#, 0#)
                If Not IsEmpty(o(1)) Then score = score + CDbl(o(1))
                If Not found Or score > bestScore Then
                    bestScore = score
                    vid = CStr(o(3))
                    found = True
                End If
            End If
        Next o
        If found Then
            regel = "R0"
            Exit Sub
        End If
    End If

    ' R1 Bestellbezug
    e = modParse.NormKey(data(i, ci.Item(COL_SAP_EBELN)))
    If Len(e) > 0 Then
        p = modParse.NormKey(data(i, ci.Item(COL_SAP_EBELP)))
        Set c = Nothing
        If Len(p) > 0 Then
            If st("EB").Exists(e & "/" & p) Then Set c = st("EB")(e & "/" & p)
        Else
            If st("EB0").Exists(e) Then Set c = st("EB0")(e)
        End If
        If Not c Is Nothing Then
            If c.Count = 1 Then
                vid = c(1)
                regel = "R1"
                Exit Sub
            End If
        End If
    End If

    vid = V_OFFEN
    maId = CStr(data(i, ci.Item(COL_MA_ID)))
    If Len(maId) = 0 Then
        regel = REGEL_OFFEN_PERNR
        Exit Sub
    End If

    ' Kandidaten: aktive Zuordnungen am Datum
    Set all = New Collection
    If st("ZU").Exists(maId) Then
        For Each z In st("ZU")(maId)
            If InRange(d, z(1), z(2)) Then
                If Not Contains(all, CStr(z(0))) Then all.Add CStr(z(0))
            End If
        Next z
    End If

    ' R2 gleiche Kontierung, R3 gleiches Projekt, R4 alle (optional)
    proj = CStr(data(i, ci.Item(COL_PROJEKT_ID)))
    For Each stufe In Array("R2", "R3", "R4")
        Set lvl = New Collection
        If stufe = "R4" Then
            If r4 Then Set lvl = all
        Else
            For Each z In all
                Set v = st("V")(CStr(z))
                If stufe = "R2" Then
                    If Len(kont) > 0 And StrComp(Trim$(CStr(v.Item(COL_KONTIERUNG))), kont, vbTextCompare) = 0 Then lvl.Add CStr(z)
                Else
                    If Len(proj) > 0 And StrComp(Trim$(CStr(v.Item(COL_PROJEKT_ID))), proj, vbTextCompare) = 0 Then lvl.Add CStr(z)
                End If
            Next z
        End If
        If lvl.Count = 1 Then
            vid = lvl(1)
            regel = CStr(stufe)
            Exit Sub
        ElseIf lvl.Count > 1 Then
            regel = REGEL_MEHRDEUTIG
            Set cands = lvl
            Exit Sub
        End If
    Next stufe
    regel = REGEL_OFFEN
End Sub

Private Function Contains(ByVal c As Collection, ByVal s As String) As Boolean
    Dim x As Variant
    For Each x In c
        If CStr(x) = s Then
            Contains = True
            Exit Function
        End If
    Next x
End Function

' R5: nach Datum (bei Gleichstand Zeilenreihenfolge); Verbrauch startet mit allen R0-R4-Buchungen.
Private Sub ResolveR5(ByRef data As Variant, ByVal n As Long, ByVal ci As Object, ByVal st As Object, _
                      ByVal pending As Collection)
    Dim cons As Object, i As Long, keys() As Double, idx() As Long, rowNr() As Long, items() As Variant
    Dim p As Variant, k As Long
    Dim order As Collection, pick As String, v As Variant, budget As Double, vid As String, regel As String

    Set cons = NewDict()
    For i = 1 To n
        regel = CStr(data(i, ci.Item(COL_ZUORD_REGEL)))
        vid = CStr(data(i, ci.Item(COL_VERTRAG_ID)))
        If Len(regel) = 2 And Left$(regel, 1) = "R" And regel <> "R5" And st("V").Exists(vid) Then
            cons(vid) = cons(vid) + CDbl(data(i, ci.Item(COL_PT)))
        End If
    Next i

    ' Collection in Array kopieren (indizierter Zugriff auf Collections ist langsam)
    ReDim keys(1 To pending.Count)
    ReDim idx(1 To pending.Count)
    ReDim rowNr(1 To pending.Count)
    ReDim items(1 To pending.Count)
    k = 0
    For Each p In pending
        k = k + 1
        keys(k) = p(0)
        rowNr(k) = p(1)
        idx(k) = k
        items(k) = p
    Next p
    SortByKey keys, idx, rowNr

    For k = 1 To pending.Count
        p = items(idx(k))
        Set order = SortCandidates(p(2), st)
        pick = order(1)
        For Each v In order
            budget = 0
            If modMaint.IsNumberValue(st("V")(CStr(v)).Item(COL_BUDGET_PT)) Then budget = st("V")(CStr(v)).Item(COL_BUDGET_PT)
            If budget > 0 And cons(CStr(v)) < budget Then
                pick = CStr(v)
                Exit For
            End If
        Next v
        i = p(1)
        data(i, ci.Item(COL_VERTRAG_ID)) = pick
        data(i, ci.Item(COL_ZUORD_REGEL)) = "R5"
        ValueRow data, i, ci, st
        cons(pick) = cons(pick) + CDbl(data(i, ci.Item(COL_PT)))
    Next k
End Sub

' Stabile Sortierung (Shellsort mit Zeilennummer als zweitem Schluessel)
Private Sub SortByKey(ByRef keys() As Double, ByRef idx() As Long, ByRef rowNr() As Long)
    Dim gap As Long, i As Long, j As Long, n As Long, tk As Double, ti As Long
    n = UBound(keys)
    gap = n \ 2
    Do While gap > 0
        For i = gap + 1 To n
            tk = keys(i)
            ti = idx(i)
            j = i
            Do While j > gap
                If Not IsBefore(tk, rowNr(ti), keys(j - gap), rowNr(idx(j - gap))) Then Exit Do
                keys(j) = keys(j - gap)
                idx(j) = idx(j - gap)
                j = j - gap
            Loop
            keys(j) = tk
            idx(j) = ti
        Next i
        gap = gap \ 2
    Loop
End Sub

Private Function IsBefore(ByVal k1 As Double, ByVal r1 As Long, ByVal k2 As Double, ByVal r2 As Long) As Boolean
    If k1 < k2 Then
        IsBefore = True
    ElseIf k1 = k2 Then
        IsBefore = (r1 < r2)
    End If
End Function

' Kandidaten nach Ende (leer zuletzt), dann Vertrags-ID
Private Function SortCandidates(ByVal cands As Collection, ByVal st As Object) As Collection
    Dim res As Collection, c As Variant, i As Long, placed As Boolean
    Set res = New Collection
    For Each c In cands
        placed = False
        For i = 1 To res.Count
            If CandBefore(CStr(c), CStr(res(i)), st) Then
                res.Add CStr(c), Before:=i
                placed = True
                Exit For
            End If
        Next i
        If Not placed Then res.Add CStr(c)
    Next c
    Set SortCandidates = res
End Function

Private Function CandBefore(ByVal a As String, ByVal b As String, ByVal st As Object) As Boolean
    Dim ea As Variant, eb As Variant
    ea = DateOrEmpty(st("V")(a).Item(COL_ENDE))
    eb = DateOrEmpty(st("V")(b).Item(COL_ENDE))
    If IsEmpty(ea) And Not IsEmpty(eb) Then Exit Function
    If Not IsEmpty(ea) And IsEmpty(eb) Then
        CandBefore = True
    ElseIf Not IsEmpty(ea) And Not IsEmpty(eb) Then
        If ea < eb Then
            CandBefore = True
        ElseIf ea = eb Then
            CandBefore = (StrComp(a, b, vbBinaryCompare) < 0)
        End If
    Else
        CandBefore = (StrComp(a, b, vbBinaryCompare) < 0)
    End If
End Function

' Zugeordnet = Buchung liegt auf einem gueltigen Vertrag (nicht OFFEN*, nicht IGNORIEREN, kein
' stornierter/unbekannter Vertrag aus einer manuellen Regel) - gleiche Definition wie Aggregate.
Public Function IsAssigned(ByVal vid As String, ByVal st As Object) As Boolean
    IsAssigned = st("V").Exists(vid)
End Function

'------------------------------------------------------------------------------
' Bewertung
'------------------------------------------------------------------------------

Private Sub ValueRow(ByRef data As Variant, ByVal i As Long, ByVal ci As Object, ByVal st As Object)
    Dim vid As String, h As Double, pt As Double, satz As Variant
    vid = CStr(data(i, ci.Item(COL_VERTRAG_ID)))
    h = CDbl(data(i, ci.Item(COL_STUNDEN)))
    If st("V").Exists(vid) Then
        pt = h / StdJePT(vid, st)
        data(i, ci.Item(COL_PT)) = pt
        satz = RateAt(vid, CDate(data(i, ci.Item(COL_DATUM))), st)
        If IsEmpty(satz) Then data(i, ci.Item(COL_EUR)) = Empty Else data(i, ci.Item(COL_EUR)) = pt * satz
    Else
        data(i, ci.Item(COL_PT)) = h / st("STD")
        data(i, ci.Item(COL_EUR)) = Empty
    End If
End Sub

Public Function StdJePT(ByVal vid As String, ByVal st As Object) As Double
    Dim v As Variant
    StdJePT = st("STD")
    If st("V").Exists(vid) Then
        v = st("V")(vid).Item(COL_STD_JE_PT)
        If modMaint.IsNumberValue(v) Then
            If v > 0 Then StdJePT = v
        End If
    End If
End Function

' Tagessatz am Datum (bei Ueberschneidung der mit dem spaetesten Gueltig ab); Empty = keiner
Public Function RateAt(ByVal vid As String, ByVal d As Date, ByVal st As Object) As Variant
    Dim k As Variant, bestAb As Variant, found As Boolean
    If Not st("KOND").Exists(vid) Then Exit Function
    For Each k In st("KOND")(vid)
        If InRange(d, k(0), k(1)) Then
            If Not found Then
                found = True
                bestAb = k(0)
                RateAt = k(2)
            ElseIf Not IsEmpty(k(0)) Then
                If IsEmpty(bestAb) Then
                    bestAb = k(0)
                    RateAt = k(2)
                ElseIf k(0) > bestAb Then
                    bestAb = k(0)
                    RateAt = k(2)
                End If
            End If
        End If
    Next k
End Function

'------------------------------------------------------------------------------
' Verdichtung
'------------------------------------------------------------------------------

' Schluessel "VERTRAG|MA|PERIODE|PROJEKT" -> Array(VERTRAG, MA, PERIODE, PROJEKT, STUNDEN, PT, EUR, ARBEITSTAGE)
' OFFEN* wird als OFFEN zusammengefasst, IGNORIEREN entfaellt. EUR/ARBEITSTAGE Empty, wenn nicht bestimmbar.
Public Function Aggregate(ByRef data As Variant, ByVal n As Long, ByVal ci As Object, ByVal st As Object) As Object
    Dim res As Object, i As Long, vid As String, ma As String, proj As String, per As Long, k As String
    Dim a As Variant, d As Date, m0 As Date, m1 As Date, v As Object, von As Date, bis As Date
    Dim cV As Long, cD As Long, cMa As Long, cProj As Long, cStd As Long, cPt As Long, cEur As Long, sv As Object

    ' Spaltenpositionen einmal ermitteln (je Zeile waeren es acht Dictionary-Zugriffe)
    cV = ci.Item(COL_VERTRAG_ID)
    cD = ci.Item(COL_DATUM)
    cMa = ci.Item(COL_MA_ID)
    cProj = ci.Item(COL_PROJEKT_ID)
    cStd = ci.Item(COL_STUNDEN)
    cPt = ci.Item(COL_PT)
    cEur = ci.Item(COL_EUR)
    Set sv = st("V")

    Set res = NewDict()
    For i = 1 To n
        vid = CStr(data(i, cV))
        If vid <> V_IGNORIEREN Then
            d = data(i, cD)
            ma = CStr(data(i, cMa))
            If sv.Exists(vid) Then
                Set v = sv(vid)
                proj = CStr(v.Item(COL_PROJEKT_ID))
            Else
                vid = V_OFFEN
                proj = CStr(data(i, cProj))
            End If
            per = Year(d) * 100 + Month(d)
            k = vid & "|" & ma & "|" & per & "|" & proj
            If res.Exists(k) Then
                a = res(k)
            Else
                a = Array(vid, ma, per, proj, 0#, 0#, Empty, Empty)
                If vid <> V_OFFEN Then
                    m0 = DateSerial(Year(d), Month(d), 1)
                    m1 = DateSerial(Year(d), Month(d) + 1, 0)
                    von = m0
                    bis = m1
                    If VarType(v.Item(COL_START)) = vbDate Then
                        If v.Item(COL_START) > von Then von = v.Item(COL_START)
                    End If
                    If VarType(v.Item(COL_ENDE)) = vbDate Then
                        If v.Item(COL_ENDE) < bis Then bis = v.Item(COL_ENDE)
                    End If
                    a(7) = modCalendar.Arbeitstage(von, bis)
                End If
            End If
            a(4) = a(4) + CDbl(data(i, cStd))
            a(5) = a(5) + CDbl(data(i, cPt))
            If Not IsEmpty(data(i, cEur)) Then
                If IsEmpty(a(6)) Then a(6) = 0#
                a(6) = a(6) + CDbl(data(i, cEur))
            End If
            res(k) = a
        End If
    Next i
    Set Aggregate = res
End Function

' Schreibt die Verdichtung nach tbl_CATS_Monat (Tabelle wird ersetzt). Monate bis CATS_ARCHIV_BIS (verdichtet,
' ohne Einzelbuchungen, modCatsArchiv) bleiben unveraendert.
Public Sub WriteMonat(ByVal agg As Object)
    Dim tb As clsTable, k As Variant, a As Variant, r As Long, archivBis As Long
    archivBis = modCatsArchiv.VerdichtetBis()
    Set tb = New clsTable
    tb.Init T_CATS_MONAT
    tb.Load
    For r = tb.RowCount To 1 Step -1
        If Not modCatsArchiv.IstArchiviert(tb.Value(r, COL_PERIODE), archivBis) Then tb.DeleteRow r
    Next r
    For Each k In agg.Keys
        a = agg(k)
        If modCatsArchiv.IstArchiviert(a(2), archivBis) Then GoTo Naechster
        r = tb.AddRow
        tb.SetValue r, COL_VERTRAG_ID, a(0)
        tb.SetValue r, COL_MA_ID, a(1)
        tb.SetValue r, COL_PERIODE, a(2)
        tb.SetValue r, COL_PROJEKT_ID, a(3)
        tb.SetValue r, COL_STUNDEN, a(4)
        tb.SetValue r, COL_PT, a(5)
        tb.SetValue r, COL_EUR, a(6)
        tb.SetValue r, COL_ARBEITSTAGE, a(7)
Naechster:
    Next k
    tb.Flush
End Sub
