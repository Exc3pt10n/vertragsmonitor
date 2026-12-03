Attribute VB_Name = "modJahresziel"
'==============================================================================
' modJahresziel - PT-Ziel je Vertrag (tbl_Jahresziel, docs Kap. 13.12a) oder je Mitarbeiter (tbl_MA_Jahresziel,
' Kap. 13.12b) und Kalenderjahr. fuerMa = True: Mitarbeiterziele (Schluessel MA_ID statt VERTRAG_ID).
' Maske: frmJahresziel, Liste: L_Jahresziele, Berechnung: modCalc.CalcJahre, Ampel JAHRESZIEL_UEBER/UNTER.
'
' Regeln: Jahr ganzzahlig und innerhalb der Vertragslaufzeit, Ziel PT >= 0, je Vertrag und Jahr ein Eintrag.
' Die Summe der Jahresziele muss nicht dem Budget entsprechen (Hinweis in der Maske).
'==============================================================================
Option Explicit

Private Function ZTab(ByVal fuerMa As Boolean) As String
    If fuerMa Then ZTab = T_MA_JAHRESZIEL Else ZTab = T_JAHRESZIEL
End Function

Private Function ZKey(ByVal fuerMa As Boolean) As String
    If fuerMa Then ZKey = COL_MA_ID Else ZKey = COL_VERTRAG_ID
End Function

' Datensatz des Bezugs (Vertrag bzw. Mitarbeiter); Nothing = unbekannt
Public Function LoadBezug(ByVal id As String, Optional ByVal fuerMa As Boolean = False) As Object
    If fuerMa Then Set LoadBezug = modMitarbeiter.LoadMitarbeiter(id) Else Set LoadBezug = modVertrag.LoadVertrag(id)
End Function

Public Function NewJahresziel(ByVal vertragId As String, ByVal jahr As Variant, ByVal zielPt As Variant, _
                              ByVal bemerkung As String, Optional ByVal jahreszielId As String = "", _
                              Optional ByVal fuerMa As Boolean = False) As Object
    Dim r As Object
    Set r = modMaint.NewRecord()
    If Len(jahreszielId) > 0 Then r(COL_JAHRESZIEL_ID) = jahreszielId
    r(ZKey(fuerMa)) = vertragId
    r(COL_JAHR) = jahr
    r(COL_ZIEL_PT) = zielPt
    r(COL_BEMERKUNG) = Trim$(bemerkung)
    Set NewJahresziel = r
End Function

' Pruefung ohne Tabellenzugriff. vertrag = Datensatz des Vertrags bzw. Mitarbeiters (Nothing = unbekannt);
' andere = Collection von Array(JAHRESZIEL_ID, JAHR) der Eintraege desselben Bezugs.
' Jahr innerhalb der Laufzeit (Vertrag) bzw. der Beschaeftigung (Eintritt/Austritt, soweit gepflegt).
Public Function Validate(ByVal rec As Object, ByVal vertrag As Object, ByVal andere As Collection, _
                         Optional ByVal fuerMa As Boolean = False) As Collection
    Dim errs As Collection, j As Long, x As Variant, hatJahr As Boolean, lo As Long, hi As Long
    Set errs = New Collection
    If vertrag Is Nothing Then
        If fuerMa Then
            errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_MITARBEITER"), CStr(rec(COL_MA_ID)))
        Else
            errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), CStr(rec(COL_VERTRAG_ID)))
        End If
        Set Validate = errs
        Exit Function
    End If
    If Not modMaint.IsNumberValue(rec(COL_JAHR)) Then
        errs.Add modText.T("VAL_PFLICHT", modText.T("JZ_JAHR"))
    ElseIf rec(COL_JAHR) <> Fix(rec(COL_JAHR)) Or rec(COL_JAHR) < 2000 Or rec(COL_JAHR) > 2100 Then
        errs.Add modText.T("JZ_ERR_JAHR", CStr(rec(COL_JAHR)))
    Else
        j = CLng(rec(COL_JAHR))
        hatJahr = True
        If fuerMa Then
            lo = 0
            hi = 9999
            If VarType(vertrag(COL_EINTRITT)) = vbDate Then lo = Year(vertrag(COL_EINTRITT))
            If VarType(vertrag(COL_AUSTRITT)) = vbDate Then hi = Year(vertrag(COL_AUSTRITT))
            If j < lo Or j > hi Then errs.Add modText.T("JZ_ERR_BESCHAEFTIGUNG", CStr(j))
        ElseIf VarType(vertrag(COL_START)) = vbDate And VarType(vertrag(COL_ENDE)) = vbDate Then
            If j < Year(vertrag(COL_START)) Or j > Year(vertrag(COL_ENDE)) Then
                errs.Add modText.T("JZ_ERR_LAUFZEIT", CStr(j), CStr(Year(vertrag(COL_START))), CStr(Year(vertrag(COL_ENDE))))
            End If
        End If
    End If
    If Not modMaint.IsNumberValue(rec(COL_ZIEL_PT)) Then
        errs.Add modText.T("VAL_PFLICHT", modText.T("JZ_ZIEL"))
    ElseIf rec(COL_ZIEL_PT) < 0 Then
        errs.Add modText.T("JZ_ERR_NEGATIV")
    End If
    If hatJahr And Not andere Is Nothing Then
        For Each x In andere
            If CStr(x(0)) <> CStr(rec(COL_JAHRESZIEL_ID)) And modMaint.IsNumberValue(x(1)) Then
                If CLng(x(1)) = j Then errs.Add modText.T("JZ_ERR_DOPPELT", CStr(j))
            End If
        Next x
    End If
    Set Validate = errs
End Function

' Vorschlag: Budget PT des Vertrags anteilig nach Arbeitstagen des Jahres innerhalb der Laufzeit (1 Nachkommastelle).
' Empty, wenn Budget oder Laufzeit fehlen oder das Jahr ausserhalb liegt.
Public Function Vorschlag(ByVal vertrag As Object, ByVal jahr As Long) As Variant
    Dim S As Date, E As Date, gesamt As Double, teil As Double, von As Date, bis As Date
    If vertrag Is Nothing Then Exit Function
    If VarType(vertrag(COL_START)) <> vbDate Or VarType(vertrag(COL_ENDE)) <> vbDate Then Exit Function
    If Not modMaint.IsNumberValue(vertrag(COL_BUDGET_PT)) Then Exit Function
    S = vertrag(COL_START)
    E = vertrag(COL_ENDE)
    If jahr < Year(S) Or jahr > Year(E) Or E < S Then Exit Function
    gesamt = modCalendar.Arbeitstage(S, E)
    If gesamt <= 0 Then Exit Function
    von = DateSerial(jahr, 1, 1)
    If von < S Then von = S
    bis = DateSerial(jahr, 12, 31)
    If bis > E Then bis = E
    teil = modCalendar.Arbeitstage(von, bis)
    Vorschlag = Round(CDbl(vertrag(COL_BUDGET_PT)) * teil / gesamt, 1)
End Function

' Eintraege eines Vertrags: Collection von Array(JAHRESZIEL_ID, JAHR)
Public Function Vorhandene(ByVal vertragId As String, Optional ByVal fuerMa As Boolean = False) As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init ZTab(fuerMa)
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, ZKey(fuerMa))) = vertragId Then
            res.Add Array(CStr(tb.Value(r, COL_JAHRESZIEL_ID)), tb.Value(r, COL_JAHR))
        End If
    Next r
    Set Vorhandene = res
End Function

Public Function Load(ByVal jahreszielId As String, Optional ByVal fuerMa As Boolean = False) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init ZTab(fuerMa)
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    r = tb.FindRow(jahreszielId)
    If r > 0 Then Set Load = modMaint.RecordFromRow(tb, r)
End Function

' Speichert (neu: ID vergeben); Rueckgabe: Fehlerliste (leer = gespeichert)
Public Function Save(ByVal rec As Object, Optional ByVal fuerMa As Boolean = False) As Collection
    Dim errs As Collection, tb As clsTable, vid As String
    vid = CStr(rec(ZKey(fuerMa)))
    Set errs = Validate(rec, LoadBezug(vid, fuerMa), Vorhandene(vid, fuerMa), fuerMa)
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If
    rec(COL_JAHR) = CLng(rec(COL_JAHR))
    rec(COL_ZIEL_PT) = CDbl(rec(COL_ZIEL_PT))
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init ZTab(fuerMa)
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    If Len(CStr(rec(COL_JAHRESZIEL_ID))) = 0 Then rec(COL_JAHRESZIEL_ID) = modIds.NextId("JAHRESZIEL")
    modMaint.SaveRecord tb, ZTab(fuerMa), Array(COL_JAHRESZIEL_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    Set Save = errs
End Function

Public Sub Delete(ByVal jahreszielId As String, Optional ByVal fuerMa As Boolean = False)
    Dim tb As clsTable, r As Long
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init ZTab(fuerMa)
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    r = tb.FindRow(jahreszielId)
    If r > 0 Then
        modMaint.DeleteRecord tb, ZTab(fuerMa), r, jahreszielId, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

' Jahreszeilen eines Vertrags fuer die Maske (2D, 0-basiert): ID, Jahr, Ziel PT, Ist PT, Forecast PT, Abweichung,
' Bemerkung. Ist/Forecast aus der letzten Berechnung (tbl_Jahr_Kennzahl bzw. tbl_MA_Jahr); Jahre mit Ziel oder Laufzeit.
Public Function ListFor(ByVal vertragId As String, Optional ByVal fuerMa As Boolean = False) As Variant
    Dim tz As clsTable, tk As clsTable, r As Long, jahre As Object, k As Variant, a() As Variant, i As Long
    Dim y As Long, sorted() As Long, n As Long, t As Long, j As Long
    Set jahre = CreateObject("Scripting.Dictionary")
    Set tz = New clsTable
    tz.Init ZTab(fuerMa)
    tz.Load
    For r = 1 To tz.RowCount
        If CStr(tz.Value(r, ZKey(fuerMa))) = vertragId And modMaint.IsNumberValue(tz.Value(r, COL_JAHR)) Then
            y = CLng(tz.Value(r, COL_JAHR))
            If Not jahre.Exists(y) Then jahre.Add y, Array(CStr(tz.Value(r, COL_JAHRESZIEL_ID)), tz.Value(r, COL_ZIEL_PT), _
                                                      Empty, Empty, CStr(tz.Value(r, COL_BEMERKUNG)))
        End If
    Next r
    Set tk = New clsTable
    If fuerMa Then tk.Init T_MA_JAHR Else tk.Init T_JAHR_KENNZAHL
    tk.Load
    For r = 1 To tk.RowCount
        If CStr(tk.Value(r, ZKey(fuerMa))) = vertragId And modMaint.IsNumberValue(tk.Value(r, COL_JAHR)) Then
            y = CLng(tk.Value(r, COL_JAHR))
            If jahre.Exists(y) Then
                k = jahre(y)
            Else
                k = Array("", Empty, Empty, Empty, "")
            End If
            k(2) = tk.Value(r, COL_IST_PT)
            k(3) = tk.Value(r, COL_FC_PT)
            jahre(y) = k
        End If
    Next r
    n = jahre.Count
    If n = 0 Then Exit Function
    ReDim sorted(0 To n - 1)
    For Each k In jahre.Keys
        sorted(i) = CLng(k)
        i = i + 1
    Next k
    For i = 1 To n - 1
        t = sorted(i)
        j = i - 1
        Do While j >= 0
            If sorted(j) <= t Then Exit Do
            sorted(j + 1) = sorted(j)
            j = j - 1
        Loop
        sorted(j + 1) = t
    Next i
    ReDim a(0 To n - 1, 0 To 6)
    For i = 0 To n - 1
        k = jahre(sorted(i))
        a(i, 0) = k(0)
        a(i, 1) = CStr(sorted(i))
        a(i, 2) = modUI.FormatUserNumber(k(1), 1)
        a(i, 3) = modUI.FormatUserNumber(k(2), 1)
        a(i, 4) = modUI.FormatUserNumber(k(3), 1)
        If modMaint.IsNumberValue(k(1)) And modMaint.IsNumberValue(k(3)) Then
            a(i, 5) = modUI.FormatUserNumber(k(3) - k(1), 1)
        Else
            a(i, 5) = ""
        End If
        a(i, 6) = k(4)
    Next i
    ListFor = a
End Function

' Hinweis zur Summe der Jahresziele im Verhaeltnis zum Budget PT
Public Function SummenText(ByVal vertragId As String, Optional ByVal fuerMa As Boolean = False) As String
    Dim tb As clsTable, r As Long, summe As Double, n As Long, v As Object
    If fuerMa Then
        SummenText = modText.T("JZ_MA_HINWEIS")
        Exit Function
    End If
    Set tb = New clsTable
    tb.Init T_JAHRESZIEL
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId And modMaint.IsNumberValue(tb.Value(r, COL_ZIEL_PT)) Then
            summe = summe + tb.Value(r, COL_ZIEL_PT)
            n = n + 1
        End If
    Next r
    Set v = modVertrag.LoadVertrag(vertragId)
    If v Is Nothing Then Exit Function
    If modMaint.IsNumberValue(v(COL_BUDGET_PT)) Then
        SummenText = modText.T("JZ_SUMME", CStr(n), modUI.FormatUserNumber(summe, 1), _
                               modUI.FormatUserNumber(v(COL_BUDGET_PT), 1))
        If Abs(summe - v(COL_BUDGET_PT)) > 0.05 And n > 0 Then
            SummenText = SummenText & " " & modText.T("JZ_SUMME_ABWEICHUNG", modUI.FormatUserNumber(summe - v(COL_BUDGET_PT), 1))
        End If
    Else
        SummenText = modText.T("JZ_SUMME_OHNE_BUDGET", CStr(n), modUI.FormatUserNumber(summe, 1))
    End If
End Function
