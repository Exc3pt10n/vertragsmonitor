Attribute VB_Name = "modKlaerung"
'==============================================================================
' modKlaerung - Klaerung offener CATS-Buchungen (docs Kap. 4 frmKlaerung, Kap. 12.4 R0)
' Spezifikation der Klaerungsliste: tools/reference_cats.py (klaerung, vorschlag)
'
'   Set g = BuildGroups(data, n, ci, st, names)   ' offene Buchungen je PERNR/Kontierung/Monat/Grund
'   Set v = Vorschlaege(maId, proj, von, bis, st)  ' passende Vertraege fuer eine Gruppe
'   Set e = ValidateOverride(rec, vorhandene)      ' Pruefung einer manuellen Regel (tbl_CATS_Override)
'   Set e = SaveOverride(rec)                      ' speichern (Audit, Aenderungsprotokoll)
'
' Eine Gruppe ist Array(KEY, PERNR, NAME, KONTIERUNG, PROJEKT, PERIODE, GRUND, BUCHUNGEN, STUNDEN,
' VON, BIS, VORSCHLAG, MA_ID); Reihenfolge: Stunden absteigend, dann KEY.
'==============================================================================
Option Explicit

Public Const G_KEY As Long = 0
Public Const G_PERNR As Long = 1
Public Const G_NAME As Long = 2
Public Const G_KONT As Long = 3
Public Const G_PROJ As Long = 4
Public Const G_PERIODE As Long = 5
Public Const G_GRUND As Long = 6
Public Const G_ANZ As Long = 7
Public Const G_STD As Long = 8
Public Const G_VON As Long = 9
Public Const G_BIS As Long = 10
Public Const G_VORSCHLAG As Long = 11
Public Const G_MA As Long = 12
Public Const GRUND_REGEL As String = "REGEL"      ' Pseudo-Gruppe: Pflege einer vorhandenen Regel

'------------------------------------------------------------------------------
' Klaerungsliste
'------------------------------------------------------------------------------

' names: MA_ID -> Anzeigename (z. B. modVertrag.MaNames); fehlt der MA, gilt MA_NAME aus CATS.
Public Function BuildGroups(ByRef data As Variant, ByVal n As Long, ByVal ci As Object, ByVal st As Object, _
                            ByVal names As Object) As Collection
    Dim d As Object, i As Long, vid As String, pk As String, kont As String, per As Long, regel As String
    Dim k As String, g As Variant, dt As Date, cName As Long, maId As String, res As Collection, key As Variant
    Dim keys() As String, std() As Double, cnt As Long, j As Long, tk As String, ts As Double

    Set d = CreateObject("Scripting.Dictionary")
    cName = 0
    If ci.Exists(COL_MA_NAME) Then cName = ci.Item(COL_MA_NAME)
    For i = 1 To n
        vid = CStr(data(i, ci.Item(COL_VERTRAG_ID)))
        If vid <> modCatsZuord.V_IGNORIEREN And Not modCatsZuord.IsAssigned(vid, st) Then
            pk = modParse.NormKey(data(i, ci.Item(COL_PERNR)))
            kont = Trim$(CStr(data(i, ci.Item(COL_KONTIERUNG))))
            dt = data(i, ci.Item(COL_DATUM))
            per = Year(dt) * 100 + Month(dt)
            regel = CStr(data(i, ci.Item(COL_ZUORD_REGEL)))
            k = pk & "|" & kont & "|" & per & "|" & regel
            If d.Exists(k) Then
                g = d(k)
            Else
                maId = ""
                If st("MA").Exists(pk) Then maId = st("MA")(pk)
                g = Array(k, CStr(data(i, ci.Item(COL_PERNR))), "", kont, CStr(data(i, ci.Item(COL_PROJEKT_ID))), per, regel, _
                          0&, 0#, dt, dt, "", maId)
                If Len(maId) > 0 Then
                    If names.Exists(maId) Then g(G_NAME) = names(maId)
                ElseIf cName > 0 Then
                    g(G_NAME) = CStr(data(i, cName))
                End If
            End If
            g(G_ANZ) = g(G_ANZ) + 1
            g(G_STD) = g(G_STD) + CDbl(data(i, ci.Item(COL_STUNDEN)))
            If dt < g(G_VON) Then g(G_VON) = dt
            If dt > g(G_BIS) Then g(G_BIS) = dt
            d(k) = g
        End If
    Next i

    ' sortieren: Stunden absteigend, dann Schluessel (binaer wie die Python-Referenz)
    Set res = New Collection
    If d.Count = 0 Then
        Set BuildGroups = res
        Exit Function
    End If
    ReDim keys(1 To d.Count)
    ReDim std(1 To d.Count)
    For Each key In d.Keys
        cnt = cnt + 1
        keys(cnt) = CStr(key)
        std(cnt) = d(key)(G_STD)
    Next key
    For i = 2 To cnt
        tk = keys(i)
        ts = std(i)
        j = i - 1
        Do While j >= 1
            If Not GroupBefore(ts, tk, std(j), keys(j)) Then Exit Do
            keys(j + 1) = keys(j)
            std(j + 1) = std(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        std(j + 1) = ts
    Next i
    For i = 1 To cnt
        g = d(keys(i))
        g(G_VORSCHLAG) = JoinList(Vorschlaege(CStr(g(G_MA)), CStr(g(G_PROJ)), CDate(g(G_VON)), CDate(g(G_BIS)), st))
        res.Add g
    Next i
    Set BuildGroups = res
End Function

Private Function GroupBefore(ByVal s1 As Double, ByVal k1 As String, ByVal s2 As Double, ByVal k2 As String) As Boolean
    If s1 > s2 Then
        GroupBefore = True
    ElseIf s1 = s2 Then
        GroupBefore = (StrComp(k1, k2, vbBinaryCompare) < 0)
    End If
End Function

Private Function JoinList(ByVal c As Collection) As String
    Dim x As Variant, s As String
    For Each x In c
        s = s & IIf(Len(s) > 0, ",", "") & CStr(x)
    Next x
    JoinList = s
End Function

' Vertragsvorschlaege: Zuordnungen des MA mit Ueberschneidung zu [von, bis], dann Vertraege im Projekt.
Public Function Vorschlaege(ByVal maId As String, ByVal proj As String, ByVal von As Date, ByVal bis As Date, _
                            ByVal st As Object) As Collection
    Dim a As Collection, p As Collection, z As Variant, vid As Variant, res As Collection, x As Variant

    Set a = New Collection
    If Len(maId) > 0 Then
        If st("ZU").Exists(maId) Then
            For Each z In st("ZU")(maId)
                If Overlaps(z(1), z(2), von, bis) Then AddSorted a, CStr(z(0))
            Next z
        End If
    End If
    Set p = New Collection
    proj = Trim$(proj)
    If Len(proj) > 0 Then
        For Each vid In st("V").Keys
            If StrComp(Trim$(CStr(st("V")(vid).Item(COL_PROJEKT_ID))), proj, vbTextCompare) = 0 Then
                If Not InList(a, CStr(vid)) Then AddSorted p, CStr(vid)
            End If
        Next vid
    End If
    Set res = New Collection
    For Each x In a
        res.Add x
    Next x
    For Each x In p
        res.Add x
    Next x
    Set Vorschlaege = res
End Function

Private Function Overlaps(ByVal ab As Variant, ByVal bis As Variant, ByVal von As Date, ByVal bis2 As Date) As Boolean
    Overlaps = True
    If Not IsEmpty(ab) Then
        If ab > bis2 Then Overlaps = False
    End If
    If Not IsEmpty(bis) Then
        If bis < von Then Overlaps = False
    End If
End Function

Private Function InList(ByVal c As Collection, ByVal s As String) As Boolean
    Dim x As Variant
    For Each x In c
        If CStr(x) = s Then
            InList = True
            Exit Function
        End If
    Next x
End Function

' sortiert einfuegen (binaer), ohne Doppelte
Private Sub AddSorted(ByVal c As Collection, ByVal s As String)
    Dim i As Long
    For i = 1 To c.Count
        If CStr(c(i)) = s Then Exit Sub
        If StrComp(s, CStr(c(i)), vbBinaryCompare) < 0 Then
            c.Add s, Before:=i
            Exit Sub
        End If
    Next i
    c.Add s
End Sub

'------------------------------------------------------------------------------
' Manuelle Regeln (tbl_CATS_Override)
'------------------------------------------------------------------------------

Public Function LoadOverrides() As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_CATS_OVERRIDE
    tb.Load
    For r = 1 To tb.RowCount
        res.Add modMaint.RecordFromRow(tb, r)
    Next r
    Set LoadOverrides = res
End Function

' Neue Regel: Ziel = VERTRAG_ID oder IGNORIEREN; kont = "" gilt fuer alle Kontierungen der Person.
Public Function NewOverride(ByVal pernr As String, ByVal kont As String, ByVal ab As Variant, ByVal bis As Variant, _
                            ByVal ziel As String, ByVal begruendung As String) As Object
    Dim rec As Object
    Set rec = modMaint.NewRecord()
    rec.Item(COL_PERNR) = Trim$(pernr)
    rec.Item(COL_KONTIERUNG) = Trim$(kont)
    rec.Item(COL_GUELTIG_AB) = ab
    rec.Item(COL_GUELTIG_BIS) = bis
    rec.Item(COL_VERTRAG_ID) = Trim$(ziel)
    rec.Item(COL_BEGRUENDUNG) = Trim$(begruendung)
    Set NewOverride = rec
End Function

' ValidateOverride(rec, vorhandeneRegeln, gueltigeZiele): Fehlertexte (leer = gueltig).
' validIds: gueltige Zielvertraege (Dictionary VERTRAG_ID -> ...). Veraendert rec nicht.
' Gleiche Person und gleiche Kontierung (bzw. beide ohne) mit ueberschneidendem Zeitraum ist nicht
' erlaubt, weil sonst unklar waere, welche Regel gilt.
Public Function ValidateOverride(ByVal rec As Object, ByVal existing As Collection, ByVal validIds As Object) As Collection
    Dim errs As Collection, o As Object, pk As String, ownId As String
    Set errs = New Collection
    If rec.Exists(COL_OVERRIDE_ID) Then ownId = CStr(rec.Item(COL_OVERRIDE_ID))
    pk = modParse.NormKey(rec.Item(COL_PERNR))
    If Len(pk) = 0 Then errs.Add modText.T("KL_ERR_PERNR")
    If VarType(rec.Item(COL_GUELTIG_AB)) <> vbDate Or VarType(rec.Item(COL_GUELTIG_BIS)) <> vbDate Then
        errs.Add modText.T("KL_ERR_ZEITRAUM")
    ElseIf rec.Item(COL_GUELTIG_AB) > rec.Item(COL_GUELTIG_BIS) Then
        errs.Add modText.T("KL_ERR_ZEITRAUM")
    End If
    If Len(CStr(rec.Item(COL_VERTRAG_ID))) = 0 Then
        errs.Add modText.T("KL_ERR_ZIEL")
    ElseIf CStr(rec.Item(COL_VERTRAG_ID)) <> modCatsZuord.V_IGNORIEREN And Not validIds.Exists(CStr(rec.Item(COL_VERTRAG_ID))) Then
        errs.Add modText.T("KL_ERR_ZIEL")
    End If
    If Len(CStr(rec.Item(COL_BEGRUENDUNG))) < 5 Then errs.Add modText.T("KL_ERR_BEGRUENDUNG")
    If errs.Count = 0 Then
        For Each o In existing
            If CStr(o.Item(COL_OVERRIDE_ID)) <> ownId And modParse.NormKey(o.Item(COL_PERNR)) = pk Then
                If StrComp(Trim$(CStr(o.Item(COL_KONTIERUNG))), CStr(rec.Item(COL_KONTIERUNG)), vbTextCompare) = 0 Then
                    If Overlaps(DateOrEmpty(o.Item(COL_GUELTIG_AB)), DateOrEmpty(o.Item(COL_GUELTIG_BIS)), _
                                rec.Item(COL_GUELTIG_AB), rec.Item(COL_GUELTIG_BIS)) Then
                        errs.Add modText.T("KL_ERR_UEBERSCHNEIDUNG", CStr(o.Item(COL_OVERRIDE_ID)))
                    End If
                End If
            End If
        Next o
    End If
    Set ValidateOverride = errs
End Function

Private Function DateOrEmpty(ByVal v As Variant) As Variant
    If VarType(v) = vbDate Then DateOrEmpty = v Else DateOrEmpty = Empty
End Function

' Gueltige Zielvertraege: alle nicht stornierten, nicht geloeschten Vertraege (wie die Regelkaskade)
Public Function ValidTargets(ByVal st As Object) As Object
    Set ValidTargets = st("V")
End Function

' Speichert eine Regel (neu: ohne OVERRIDE_ID; Aenderung: mit vorhandener ID). Liefert die Fehler (leer = gespeichert).
Public Function SaveOverride(ByVal rec As Object, ByVal st As Object) As Collection
    Dim errs As Collection, tb As clsTable
    Set errs = ValidateOverride(rec, LoadOverrides(), ValidTargets(st))
    If errs.Count > 0 Then
        Set SaveOverride = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_CATS_OVERRIDE
    tb.Load
    tb.BuildIndex COL_OVERRIDE_ID
    If Len(CStr(rec.Item(COL_OVERRIDE_ID))) = 0 Then rec.Item(COL_OVERRIDE_ID) = modIds.NextId("CATS_OVERRIDE")
    modMaint.SaveRecord tb, T_CATS_OVERRIDE, Array(COL_OVERRIDE_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modKlaerung", "SaveOverride", CStr(rec.Item(COL_OVERRIDE_ID)) & " " & CStr(rec.Item(COL_VERTRAG_ID))
    Set SaveOverride = errs
End Function

Public Sub DeleteOverride(ByVal overrideId As String)
    Dim tb As clsTable, r As Long
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_CATS_OVERRIDE
    tb.Load
    tb.BuildIndex COL_OVERRIDE_ID
    r = tb.FindRow(overrideId)
    If r > 0 Then
        modMaint.DeleteRecord tb, T_CATS_OVERRIDE, r, overrideId, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

' Regeln einer Person fuer die Anzeige: 2D-Array (0-basiert) ID, Kontierung, Ab, Bis, Ziel, Begruendung; Empty = keine
Public Function ListOverrides(ByVal pernr As String) As Variant
    Dim o As Object, c As Collection, a() As Variant, i As Long, pk As String
    pk = modParse.NormKey(pernr)
    Set c = New Collection
    For Each o In LoadOverrides()
        If modParse.NormKey(o.Item(COL_PERNR)) = pk Then c.Add o
    Next o
    If c.Count = 0 Then Exit Function
    ReDim a(0 To c.Count - 1, 0 To 5)
    i = 0
    For Each o In c
        a(i, 0) = CStr(o.Item(COL_OVERRIDE_ID))
        a(i, 1) = CStr(o.Item(COL_KONTIERUNG))
        a(i, 2) = modUI.FormatUserDate(o.Item(COL_GUELTIG_AB))
        a(i, 3) = modUI.FormatUserDate(o.Item(COL_GUELTIG_BIS))
        a(i, 4) = CStr(o.Item(COL_VERTRAG_ID))
        a(i, 5) = CStr(o.Item(COL_BEGRUENDUNG))
        i = i + 1
    Next o
    ListOverrides = a
End Function

' Regel als Datensatz (Nothing = nicht gefunden)
Public Function LoadOverride(ByVal overrideId As String) As Object
    Dim o As Object
    For Each o In LoadOverrides()
        If CStr(o.Item(COL_OVERRIDE_ID)) = overrideId Then
            Set LoadOverride = o
            Exit Function
        End If
    Next o
End Function

' Pseudo-Gruppe fuer die Pflege einer vorhandenen Regel in frmKlaerung (Liste Zuordnungsregeln):
' Person und Kontierung der Regel, Zeitraum der Regel, Zielvertrag als Vorschlag, Grund "REGEL", keine Buchungen.
Public Function RegelGruppe(ByVal overrideId As String) As Variant
    Dim o As Object, g(0 To 12) As Variant, maId As String, nm As String, ab As Variant
    Set o = LoadOverride(overrideId)
    If o Is Nothing Then Exit Function
    ab = o.Item(COL_GUELTIG_AB)
    If VarType(ab) <> vbDate Then ab = Date
    MaZuPernr CStr(o.Item(COL_PERNR)), maId, nm
    g(G_KEY) = "REGEL|" & overrideId
    g(G_PERNR) = CStr(o.Item(COL_PERNR))
    g(G_NAME) = nm
    g(G_KONT) = CStr(o.Item(COL_KONTIERUNG))
    g(G_PROJ) = ""
    g(G_PERIODE) = modCalendar.Periode(ab)
    g(G_GRUND) = GRUND_REGEL
    g(G_ANZ) = 0
    g(G_STD) = 0
    g(G_VON) = o.Item(COL_GUELTIG_AB)
    g(G_BIS) = o.Item(COL_GUELTIG_BIS)
    If CStr(o.Item(COL_VERTRAG_ID)) <> modCatsZuord.V_IGNORIEREN Then g(G_VORSCHLAG) = CStr(o.Item(COL_VERTRAG_ID))
    g(G_MA) = maId
    RegelGruppe = g
End Function

' Mitarbeiter-ID und Anzeigename zur Personalnummer ("" = nicht angelegt)
Private Sub MaZuPernr(ByVal pernr As String, ByRef maId As String, ByRef nm As String)
    Dim tb As clsTable, r As Long, pk As String
    pk = modParse.NormKey(pernr)
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    For r = 1 To tb.RowCount
        If modParse.NormKey(tb.Value(r, COL_PERNR)) = pk Then
            maId = CStr(tb.Value(r, COL_MA_ID))
            nm = modMitarbeiter.DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME))
            Exit Sub
        End If
    Next r
End Sub

' Gruppe zur Zeile der Klaerungsliste (PERNR, Kontierung, Periode, Grund) aus dem aktuellen Bestand;
' Empty, wenn die Buchungen inzwischen zugeordnet sind.
Public Function FindGroup(ByVal pernr As String, ByVal kont As String, ByVal per As Long, ByVal grund As String) As Variant
    Dim data As Variant, n As Long, ci As Object, st As Object, g As Variant, k As String
    modImportCATS.LoadExisting data, n, ci
    Set st = modCatsZuord.LoadState()
    k = modParse.NormKey(pernr) & "|" & Trim$(kont) & "|" & per & "|" & grund
    For Each g In BuildGroups(data, n, ci, st, modVertrag.MaNames())
        If g(G_KEY) = k Then
            FindGroup = g
            Exit Function
        End If
    Next g
End Function

Public Function GrundText(ByVal regel As String) As String
    Select Case regel
        Case GRUND_REGEL: GrundText = modText.T("KL_GRUND_REGEL")
        Case "R0": GrundText = modText.T("ZUORD_OFFEN_R0")
        Case modCatsZuord.REGEL_OFFEN_PERNR: GrundText = modText.T("ZUORD_OFFEN_PERNR")
        Case modCatsZuord.REGEL_MEHRDEUTIG: GrundText = modText.T("ZUORD_OFFEN_MEHRDEUTIG")
        Case Else: GrundText = modText.T("ZUORD_OFFEN")
    End Select
End Function
