Attribute VB_Name = "modJahresziel"
'==============================================================================
' modJahresziel - PT-Ziel je Vertrag, Person und Kalenderjahr (tbl_Jahresziel, docs Kap. 13.12b)
' Maske: frmJahresziel (am Vertrag, Person waehlen), Liste: L_MaJahresziele, Berechnung: modCalc.CalcMaJahre
' (taeglich zum letzten Buchungstag) und modCalc.CalcJahre (Vertragssumme zum Monatsende, Ampel des Vertrags).
'
' Regeln: Person muss dem Vertrag zugeordnet sein; Jahr ganzzahlig und innerhalb der Vertragslaufzeit;
' Ziel PT >= 0; je Vertrag, Person und Jahr ein Eintrag. Externe: eine Person je Vertrag (vorbelegt).
' Migriere uebernimmt Altbestand (Ziel nur je Vertrag bzw. nur je Person) beim Build.
'==============================================================================
Option Explicit

' Zuordnung aktiv: alles ausser ausdruecklich FALSCH (leer = aktiv)
Private Function Aktiv(ByVal v As Variant) As Boolean
    Aktiv = True
    If VarType(v) = vbBoolean Then Aktiv = v
End Function

Public Function NewJahresziel(ByVal vertragId As String, ByVal maId As String, ByVal jahr As Variant, _
                              ByVal zielPt As Variant, ByVal bemerkung As String, _
                              Optional ByVal jahreszielId As String = "") As Object
    Dim r As Object
    Set r = modMaint.NewRecord()
    If Len(jahreszielId) > 0 Then r(COL_JAHRESZIEL_ID) = jahreszielId
    r(COL_VERTRAG_ID) = vertragId
    r(COL_MA_ID) = maId
    r(COL_JAHR) = jahr
    r(COL_ZIEL_PT) = zielPt
    r(COL_BEMERKUNG) = Trim$(bemerkung)
    Set NewJahresziel = r
End Function

' Pruefung ohne Tabellenzugriff. vertrag = Datensatz des Vertrags (Nothing = unbekannt);
' zugeordnet = Dictionary MA_ID -> Name der dem Vertrag zugeordneten Personen (Nothing = nicht pruefen);
' andere = Collection von Array(JAHRESZIEL_ID, JAHR, MA_ID) der Eintraege desselben Vertrags
Public Function Validate(ByVal rec As Object, ByVal vertrag As Object, ByVal zugeordnet As Object, _
                         ByVal andere As Collection) As Collection
    Dim errs As Collection, j As Long, x As Variant, hatJahr As Boolean, ma As String
    Set errs = New Collection
    If vertrag Is Nothing Then
        errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), CStr(rec(COL_VERTRAG_ID)))
        Set Validate = errs
        Exit Function
    End If
    ma = CStr(rec(COL_MA_ID))
    If Len(ma) = 0 Then
        errs.Add modText.T("VAL_PFLICHT", modText.T("JZ_PERSON"))
    ElseIf Not zugeordnet Is Nothing Then
        If Not zugeordnet.Exists(ma) Then errs.Add modText.T("JZ_ERR_PERSON", ma)
    End If
    If Not modMaint.IsNumberValue(rec(COL_JAHR)) Then
        errs.Add modText.T("VAL_PFLICHT", modText.T("JZ_JAHR"))
    ElseIf rec(COL_JAHR) <> Fix(rec(COL_JAHR)) Or rec(COL_JAHR) < 2000 Or rec(COL_JAHR) > 2100 Then
        errs.Add modText.T("JZ_ERR_JAHR", CStr(rec(COL_JAHR)))
    Else
        j = CLng(rec(COL_JAHR))
        hatJahr = True
        If VarType(vertrag(COL_START)) = vbDate And VarType(vertrag(COL_ENDE)) = vbDate Then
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
    If hatJahr And Len(ma) > 0 And Not andere Is Nothing Then
        For Each x In andere
            If CStr(x(0)) <> CStr(rec(COL_JAHRESZIEL_ID)) And modMaint.IsNumberValue(x(1)) And CStr(x(2)) = ma Then
                If CLng(x(1)) = j Then errs.Add modText.T("JZ_ERR_DOPPELT", CStr(j))
            End If
        Next x
    End If
    Set Validate = errs
End Function

' Vorschlag: Budget PT des Vertrags anteilig nach Arbeitstagen des Jahres innerhalb der Laufzeit (1 Nachkommastelle),
' geteilt durch die Zahl der Personen. Empty, wenn Budget oder Laufzeit fehlen oder das Jahr ausserhalb liegt.
Public Function Vorschlag(ByVal vertrag As Object, ByVal jahr As Long, Optional ByVal anzPersonen As Long = 1) As Variant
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
    If anzPersonen < 1 Then anzPersonen = 1
    Vorschlag = Round(CDbl(vertrag(COL_BUDGET_PT)) * teil / gesamt / anzPersonen, 1)
End Function

' Dem Vertrag zugeordnete Personen (aktive Zuordnungen): Dictionary MA_ID -> Anzeigename
Public Function Personen(ByVal vertragId As String) As Object
    Dim tb As clsTable, tm As clsTable, r As Long, q As Long, d As Object, ma As String, nm As String
    Set d = CreateObject("Scripting.Dictionary")
    Set tb = New clsTable
    tb.Init T_ZUORDNUNG
    tb.Load
    Set tm = New clsTable
    tm.Init T_MITARBEITER
    tm.Load
    tm.BuildIndex COL_MA_ID
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId And Aktiv(tb.Value(r, COL_AKTIV)) Then
            ma = CStr(tb.Value(r, COL_MA_ID))
            If Len(ma) > 0 And Not d.Exists(ma) Then
                nm = ma
                q = tm.FindRow(ma)
                If q > 0 Then nm = modMitarbeiter.DisplayName(tm.Value(q, COL_NACHNAME), tm.Value(q, COL_VORNAME))
                d.Add ma, nm
            End If
        End If
    Next r
    Set Personen = d
End Function

' Eintraege eines Vertrags: Collection von Array(JAHRESZIEL_ID, JAHR, MA_ID)
Public Function Vorhandene(ByVal vertragId As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_JAHRESZIEL
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId Then
            res.Add Array(CStr(tb.Value(r, COL_JAHRESZIEL_ID)), tb.Value(r, COL_JAHR), CStr(tb.Value(r, COL_MA_ID)))
        End If
    Next r
    Set Vorhandene = res
End Function

Public Function Load(ByVal jahreszielId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_JAHRESZIEL
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    r = tb.FindRow(jahreszielId)
    If r > 0 Then Set Load = modMaint.RecordFromRow(tb, r)
End Function

' Speichert (neu: ID vergeben); Rueckgabe: Fehlerliste (leer = gespeichert)
Public Function Save(ByVal rec As Object) As Collection
    Dim errs As Collection, tb As clsTable, vid As String
    vid = CStr(rec(COL_VERTRAG_ID))
    Set errs = Validate(rec, modVertrag.LoadVertrag(vid), Personen(vid), Vorhandene(vid))
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If
    rec(COL_JAHR) = CLng(rec(COL_JAHR))
    rec(COL_ZIEL_PT) = CDbl(rec(COL_ZIEL_PT))
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_JAHRESZIEL
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    If Len(CStr(rec(COL_JAHRESZIEL_ID))) = 0 Then rec(COL_JAHRESZIEL_ID) = modIds.NextId("JAHRESZIEL")
    modMaint.SaveRecord tb, T_JAHRESZIEL, Array(COL_JAHRESZIEL_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    Set Save = errs
End Function

Public Sub Delete(ByVal jahreszielId As String)
    Dim tb As clsTable, r As Long
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_JAHRESZIEL
    tb.Load
    tb.BuildIndex COL_JAHRESZIEL_ID
    r = tb.FindRow(jahreszielId)
    If r > 0 Then
        modMaint.DeleteRecord tb, T_JAHRESZIEL, r, jahreszielId, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

' Ziele eines Vertrags fuer die Maske (2D, 0-basiert): ID, Person, Jahr, Ziel PT, Ist PT, Hochrechnung, Abweichung,
' Bemerkung, MA_ID. Ist/Hochrechnung aus der letzten Berechnung (tbl_MA_Jahr, Jahr des letzten Buchungstags).
Public Function ListFor(ByVal vertragId As String) As Variant
    Dim tz As clsTable, tk As clsTable, r As Long, n As Long, a() As Variant, i As Long, pers As Object, ma As String
    Dim ist As Object, fc As Object, key As String, prim() As Double, sec() As String, order() As Long, rows() As Long
    Set pers = Personen(vertragId)
    Set ist = CreateObject("Scripting.Dictionary")
    Set fc = CreateObject("Scripting.Dictionary")
    Set tk = New clsTable
    tk.Init T_MA_JAHR
    tk.Load
    For r = 1 To tk.RowCount
        If CStr(tk.Value(r, COL_VERTRAG_ID)) = vertragId Then
            key = CStr(tk.Value(r, COL_MA_ID)) & "|" & CStr(tk.Value(r, COL_JAHR))
            ist(key) = tk.Value(r, COL_IST_PT)
            fc(key) = tk.Value(r, COL_FC_PT)
        End If
    Next r
    Set tz = New clsTable
    tz.Init T_JAHRESZIEL
    tz.Load
    For r = 1 To tz.RowCount
        If CStr(tz.Value(r, COL_VERTRAG_ID)) = vertragId Then n = n + 1
    Next r
    If n = 0 Then Exit Function
    ReDim rows(1 To n)
    ReDim prim(1 To n)
    ReDim sec(1 To n)
    n = 0
    For r = 1 To tz.RowCount
        If CStr(tz.Value(r, COL_VERTRAG_ID)) = vertragId Then
            n = n + 1
            rows(n) = r
            If modMaint.IsNumberValue(tz.Value(r, COL_JAHR)) Then prim(n) = tz.Value(r, COL_JAHR)
            sec(n) = CStr(tz.Value(r, COL_MA_ID))
        End If
    Next r
    order = modListen.SortOrder(prim, sec)
    ReDim a(0 To n - 1, 0 To 8)
    For i = 1 To n
        r = rows(order(i))
        ma = CStr(tz.Value(r, COL_MA_ID))
        key = ma & "|" & CStr(tz.Value(r, COL_JAHR))
        a(i - 1, 0) = CStr(tz.Value(r, COL_JAHRESZIEL_ID))
        If pers.Exists(ma) Then
            a(i - 1, 1) = pers(ma)
        ElseIf Len(ma) > 0 Then
            a(i - 1, 1) = ma
        Else
            a(i - 1, 1) = modText.T("JZ_OHNE_PERSON")
        End If
        a(i - 1, 2) = CStr(tz.Value(r, COL_JAHR))
        a(i - 1, 3) = modUI.FormatUserNumber(tz.Value(r, COL_ZIEL_PT), 1)
        a(i - 1, 4) = modUI.FormatUserNumber(ist(key), 1)
        a(i - 1, 5) = modUI.FormatUserNumber(fc(key), 1)
        If modMaint.IsNumberValue(tz.Value(r, COL_ZIEL_PT)) And modMaint.IsNumberValue(fc(key)) Then
            a(i - 1, 6) = modUI.FormatUserNumber(fc(key) - tz.Value(r, COL_ZIEL_PT), 1)
        End If
        a(i - 1, 7) = CStr(tz.Value(r, COL_BEMERKUNG))
        a(i - 1, 8) = ma
    Next i
    ListFor = a
End Function

' Hinweis: Summe der Ziele im Verhaeltnis zum Budget PT des Vertrags
Public Function SummenText(ByVal vertragId As String) As String
    Dim tb As clsTable, r As Long, summe As Double, n As Long, v As Object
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
    Else
        SummenText = modText.T("JZ_SUMME_OHNE_BUDGET", CStr(n), modUI.FormatUserNumber(summe, 1))
    End If
End Function

'------------------------------------------------------------------------------
' Uebernahme des Altbestands (beim Build, modApp.App_AfterBuild)
'------------------------------------------------------------------------------

' (a) Ziele ohne Person in tbl_Jahresziel: Person setzen, wenn der Vertrag genau eine aktive Person hat.
' (b) Ziele nur je Person (tbl_MA_Jahresziel, veraltet): nach tbl_Jahresziel uebernehmen, wenn die Person im Jahr genau
'     einem Vertrag zugeordnet ist (Zuordnung ueberschneidet das Jahr); uebernommene Zeilen werden entfernt.
' Rueckgabe: Protokollzeile ("" = nichts zu tun)
Public Function Migriere() As String
    Dim tz As clsTable, tm As clsTable, tu As clsTable, r As Long, q As Long, nA As Long, nB As Long, nOffen As Long
    Dim vid As String, ma As String, y As Long, kand As Object, rec As Object, ab As Variant, bis As Variant
    Dim pers As Object, k As Variant, dup As Boolean, ziel As String

    Set tz = New clsTable
    tz.Init T_JAHRESZIEL
    tz.Load
    Set tu = New clsTable
    tu.Init T_ZUORDNUNG
    tu.Load
    ' (a)
    For r = 1 To tz.RowCount
        If Len(CStr(tz.Value(r, COL_MA_ID))) = 0 Then
            vid = CStr(tz.Value(r, COL_VERTRAG_ID))
            Set pers = CreateObject("Scripting.Dictionary")
            For q = 1 To tu.RowCount
                If CStr(tu.Value(q, COL_VERTRAG_ID)) = vid And Aktiv(tu.Value(q, COL_AKTIV)) Then pers(CStr(tu.Value(q, COL_MA_ID))) = True
            Next q
            If pers.Count = 1 Then
                For Each k In pers.Keys
                    tz.SetValue r, COL_MA_ID, CStr(k)
                Next k
                nA = nA + 1
            Else
                nOffen = nOffen + 1
            End If
        End If
    Next r
    ' (b)
    Set tm = New clsTable
    tm.Init T_MA_JAHRESZIEL
    tm.Load
    For r = tm.RowCount To 1 Step -1
        ma = CStr(tm.Value(r, COL_MA_ID))
        If modMaint.IsNumberValue(tm.Value(r, COL_JAHR)) Then
            y = CLng(tm.Value(r, COL_JAHR))
            Set kand = CreateObject("Scripting.Dictionary")
            For q = 1 To tu.RowCount
                If CStr(tu.Value(q, COL_MA_ID)) = ma And Aktiv(tu.Value(q, COL_AKTIV)) Then
                    ab = tu.Value(q, COL_GUELTIG_AB)
                    bis = tu.Value(q, COL_GUELTIG_BIS)
                    If (VarType(ab) <> vbDate Or ab <= DateSerial(y, 12, 31)) And _
                       (VarType(bis) <> vbDate Or bis >= DateSerial(y, 1, 1)) Then kand(CStr(tu.Value(q, COL_VERTRAG_ID))) = True
                End If
            Next q
            If kand.Count = 1 Then
                For Each k In kand.Keys
                    ziel = CStr(k)
                Next k
                dup = False
                For q = 1 To tz.RowCount
                    If Not tz.IsDeleted(q) Then
                        If CStr(tz.Value(q, COL_VERTRAG_ID)) = ziel And CStr(tz.Value(q, COL_MA_ID)) = ma And _
                           CStr(tz.Value(q, COL_JAHR)) = CStr(y) Then dup = True
                    End If
                Next q
                If Not dup Then
                    q = tz.AddRow
                    tz.SetValue q, COL_JAHRESZIEL_ID, modIds.NextId("JAHRESZIEL")
                    tz.SetValue q, COL_VERTRAG_ID, ziel
                    tz.SetValue q, COL_MA_ID, ma
                    tz.SetValue q, COL_JAHR, y
                    tz.SetValue q, COL_ZIEL_PT, tm.Value(r, COL_ZIEL_PT)
                    tz.SetValue q, COL_BEMERKUNG, tm.Value(r, COL_BEMERKUNG)
                End If
                tm.DeleteRow r
                nB = nB + 1
            Else
                nOffen = nOffen + 1
            End If
        End If
    Next r
    If nA + nB + nOffen = 0 Then Exit Function
    If nA + nB > 0 Then
        tz.Flush
        tm.Flush
    End If
    Migriere = "Jahresziele: " & nA & " Vertragsziele um die Person ergaenzt, " & nB & _
               " Personenziele dem Vertrag zugeordnet, " & nOffen & " nicht eindeutig (bitte von Hand pflegen)"
End Function
