Attribute VB_Name = "modImportFLM"
'==============================================================================
' modImportFLM - Import "Fremdleistungsmanagement Zuordnungen" (docs Kap. 11.5)
' Spezifikation und Erwartungswerte: tools/reference_import_flm.py
'
'   state = LoadState()                     ' aktueller Datenbestand (Lieferanten, MA, Vertraege, ...)
'   Analyze records, state, plan, 8, True   ' -> plan: NEU / AENDERN / GLEICH je Bereich + Hinweise
'   Commit plan, importId, state            ' schreibt die Tabellen (Historie: modImport.WriteHistory)
'
' Leere Zellen der Datei ueberschreiben keine vorhandenen Werte: Felder ohne Wert fehlen im Datensatz
' und werden weder verglichen noch geschrieben.
'
' Schluessel: Mitarbeiter = Personalnummer ohne fuehrende Nullen, Vertrag = "EBELN/EBELP"
' (ohne fuehrende Nullen), Zuordnung = Person|Vertrag|Gueltig ab (ISO).
' Analyze greift auf keine Tabelle zu (testbar mit EmptyState/StateFromPlan).
'==============================================================================
Option Explicit

Public Const IMPORT_TYP As String = "ZUORDNUNG"
Public Const AKT_NEU As String = "NEU"
Public Const AKT_AENDERN As String = "AENDERN"
Public Const AKT_GLEICH As String = "GLEICH"
Public Const OFFEN_AB_JAHR As Long = 2100      ' Vertragsende ab diesem Jahr = unbefristet (SAP 31.12.9999)

'------------------------------------------------------------------------------
' Datenbestand
'------------------------------------------------------------------------------

Public Function EmptyState() As Object
    Dim st As Object
    Set st = CreateObject("Scripting.Dictionary")
    st.Add "LIEF", NewDict()
    st.Add "MA", NewDict()
    st.Add "VERTRAG", NewDict()
    st.Add "KOND", NewDict()        ' VERTRAG_ID -> Array(Anzahl, Tagessatz mit spaetestem Gueltig ab, Gueltig ab)
    st.Add "ZU", NewDict()          ' MA_ID|VERTRAG_ID|AB -> Datensatz
    st.Add "MUSTER", New Collection ' Array(Muster, Projekt, Prioritaet)
    Set EmptyState = st
End Function

Private Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NewDict = d
End Function

Public Function LoadState() As Object
    Dim st As Object, tb As clsTable, r As Long, rec As Object, k As String, cnt As Variant, d As Object
    Set st = EmptyState()

    Set tb = New clsTable
    tb.Init T_LIEFERANT
    tb.Load
    Set d = st("LIEF")
    For r = 1 To tb.RowCount
        Set d(modParse.NormKey(tb.Value(r, COL_LIEFERANT_ID))) = modMaint.RecordFromRow(tb, r)
    Next r

    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    Set d = st("MA")
    For r = 1 To tb.RowCount
        k = modParse.NormKey(tb.Value(r, COL_PERNR))
        If Len(k) > 0 Then Set d(k) = modMaint.RecordFromRow(tb, r)
    Next r

    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    Set d = st("VERTRAG")
    For r = 1 To tb.RowCount
        k = VertragKey(tb.Value(r, COL_SAP_EBELN), tb.Value(r, COL_SAP_EBELP))
        If Len(modParse.NormKey(tb.Value(r, COL_SAP_EBELN))) > 0 Then Set d(k) = modMaint.RecordFromRow(tb, r)
    Next r

    Set tb = New clsTable
    tb.Init T_KONDITION
    tb.Load
    Set d = st("KOND")
    For r = 1 To tb.RowCount
        k = CStr(tb.Value(r, COL_VERTRAG_ID))
        If d.Exists(k) Then
            cnt = d(k)
            cnt(0) = cnt(0) + 1
            If LaterDate(tb.Value(r, COL_GUELTIG_AB), cnt(2)) Then
                cnt(1) = tb.Value(r, COL_TAGESSATZ)
                cnt(2) = tb.Value(r, COL_GUELTIG_AB)
            End If
            d(k) = cnt
        Else
            d(k) = Array(1, tb.Value(r, COL_TAGESSATZ), tb.Value(r, COL_GUELTIG_AB))
        End If
    Next r

    Set tb = New clsTable
    tb.Init T_ZUORDNUNG
    tb.Load
    Set d = st("ZU")
    For r = 1 To tb.RowCount
        If Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) Then
            Set rec = modMaint.RecordFromRow(tb, r)
            Set d(ZuKey(CStr(rec(COL_MA_ID)), CStr(rec(COL_VERTRAG_ID)), rec(COL_GUELTIG_AB))) = rec
        End If
    Next r

    st.Remove "MUSTER"
    st.Add "MUSTER", modProjekt.LoadKontierungsmuster()
    Set LoadState = st
End Function

' True, wenn a ein Datum nach b ist (b ohne Datum zaehlt als frueher)
Private Function LaterDate(ByVal a As Variant, ByVal b As Variant) As Boolean
    If VarType(a) <> vbDate Then Exit Function
    If VarType(b) <> vbDate Then
        LaterDate = True
    Else
        LaterDate = (a > b)
    End If
End Function

' Wahrheitswert aus SAP-Export: true/wahr/x/ja/1 (Boolean-Zellen liefern je nach Sprache "Wahr"/"True")
Public Function IstWahr(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        IstWahr = v
        Exit Function
    End If
    s = LCase$(Trim$(CStr(v)))
    IstWahr = (s = "true" Or s = "wahr" Or s = "x" Or s = "ja" Or s = "1")
End Function

Public Function VertragKey(ByVal ebeln As Variant, ByVal ebelp As Variant) As String
    VertragKey = modParse.NormKey(ebeln) & "/" & modParse.NormKey(ebelp)
End Function

Private Function ZuKey(ByVal person As String, ByVal vertrag As String, ByVal ab As Variant) As String
    ZuKey = person & "|" & vertrag & "|" & IsoDate(ab)
End Function

Private Function IsoDate(ByVal v As Variant) As String
    If VarType(v) = vbDate Then IsoDate = Format$(v, "yyyy-mm-dd")
End Function

'------------------------------------------------------------------------------
' Analyse
'------------------------------------------------------------------------------

Public Sub Analyze(ByVal records As Collection, ByVal state As Object, ByVal plan As clsImportPlan, _
                   ByVal stdJePT As Double, ByVal mengeJePerson As Boolean)
    Dim lief As Object, ma As Object, maOrder As Collection, vRows As Object, vOrder As Collection
    Dim rec As Object, pk As String, vk As String, lid As String, m As Object, f As Variant, k As Variant
    Dim seen As Object, dk As String

    If stdJePT <= 0 Then stdJePT = 8
    Set lief = NewDict()
    Set ma = NewDict()
    Set maOrder = New Collection
    Set vRows = NewDict()
    Set vOrder = New Collection
    Set seen = NewDict()

    ' 1. Zeilen nach Lieferant, Person und Bestellposition sammeln
    For Each rec In records
        pk = modParse.NormKey(rec.Item(COL_PERNR))
        vk = VertragKey(rec.Item(COL_SAP_EBELN), rec.Item(COL_SAP_EBELP))
        If IstWahr(rec.Item("ZU_GELOESCHT")) Then
            ' geloeschte Personenzuordnung: nicht importieren (bestehende Zuordnungen bleiben unveraendert)
            plan.AddMessage rec.Item("_ROW"), "ZU_GELOESCHT", CStr(rec.Item(COL_PERNR)), "WARNUNG", _
                            modText.T("IMP_ZU_GELOESCHT", CStr(rec.Item(COL_PERNR)), vk)
            GoTo NaechsteZeile
        End If
        ' doppelte Zeile (Person, Position, Gueltig ab): nur einmal verarbeiten (Menge sonst doppelt)
        dk = pk & "|" & vk & "|" & IsoDate(rec.Item(COL_GUELTIG_AB))
        If seen.Exists(dk) Then
            plan.AddMessage rec.Item("_ROW"), COL_PERNR, CStr(rec.Item(COL_PERNR)), "WARNUNG", _
                            modText.T("IMP_HINWEIS_DOPPELT", CStr(rec.Item(COL_PERNR)), vk)
            GoTo NaechsteZeile
        End If
        seen.Add dk, True
        lid = CStr(rec.Item(COL_LIEFERANT_ID))
        If Len(lid) > 0 Then
            If Not lief.Exists(lid) Then lief.Add lid, ""
            If Len(lief(lid)) = 0 And Len(CStr(rec.Item("LIEFERANT_NAME"))) > 0 Then lief(lid) = CStr(rec.Item("LIEFERANT_NAME"))
        End If
        If Not ma.Exists(pk) Then
            Set m = modMaint.NewRecord()
            m(COL_PERNR) = CStr(rec.Item(COL_PERNR))
            m(COL_STATUS) = "AKTIV"
            ma.Add pk, m
            maOrder.Add pk
        End If
        Set m = ma(pk)
        For Each f In Array(COL_NACHNAME, COL_VORNAME, COL_OE, COL_KOSTENSTELLE, COL_LIEFERANT_ID)
            If Not m.Exists(f) Then
                If Len(CStr(rec.Item(f))) > 0 Then m(f) = CStr(rec.Item(f))
            End If
        Next f
        If IstWahr(rec.Item("PERS_SPERRKZ")) Or IstWahr(rec.Item("PERS_LOESCHKZ")) Then m(COL_STATUS) = "INAKTIV"
        If Not vRows.Exists(vk) Then
            vRows.Add vk, New Collection
            vOrder.Add vk
        End If
        vRows(vk).Add rec
NaechsteZeile:
    Next rec

    ' 2. Lieferanten
    For Each k In lief.Keys
        Set rec = modMaint.NewRecord()
        rec.Item(COL_LIEFERANT_ID) = CStr(k)
        If Len(CStr(lief(k))) > 0 Then rec.Item(COL_NAME) = CStr(lief(k))
        AddCompared plan.Lieferanten, CStr(k), rec, state("LIEF"), modParse.NormKey(k), Array(COL_NAME), _
                    Array(COL_LIEFERANT_ID)
    Next k

    ' 3. Mitarbeiter
    For Each k In maOrder
        Set m = ma(CStr(k))
        If m(COL_STATUS) = "INAKTIV" Then
            plan.AddMessage "", COL_PERNR, CStr(m(COL_PERNR)), "WARNUNG", _
                modText.T("IMP_HINWEIS_INAKTIV", modMitarbeiter.DisplayName(m(COL_NACHNAME), m(COL_VORNAME)), CStr(m(COL_PERNR)))
        End If
        If Not state("MA").Exists(CStr(k)) Then
            m(COL_MA_ART) = "EXTERN"
            m(COL_CATS_RELEVANT) = True
        ElseIf m(COL_STATUS) = "AKTIV" Then
            ' bestehende Mitarbeiter werden nicht reaktiviert, nur bei Sperr-/Loeschkennzeichen deaktiviert
            m.Remove COL_STATUS
        End If
        AddCompared plan.Mitarbeiter, CStr(k), m, state("MA"), CStr(k), _
                    Array(COL_NACHNAME, COL_VORNAME, COL_OE, COL_KOSTENSTELLE, COL_LIEFERANT_ID, COL_STATUS), _
                    Array(COL_MA_ID, COL_PERNR)
    Next k

    ' 4. Vertraege, Tagessaetze, Zuordnungen
    For Each k In vOrder
        AnalyzeVertrag CStr(k), vRows(CStr(k)), state, plan, stdJePT, mengeJePerson
    Next k
End Sub

Private Sub AnalyzeVertrag(ByVal vk As String, ByVal rows As Collection, ByVal state As Object, ByVal plan As clsImportPlan, _
                           ByVal stdJePT As Double, ByVal mengeJePerson As Boolean)
    Dim v As Object, r As Object, qty As Double, q As Double
    Dim price As Variant, unitText As String, isHours As Boolean, unitOk As Boolean, startD As Variant, endD As Variant
    Dim kd As Object, z As Object, pk As String, ab As Variant, bis As Variant, existing As Object, vid As String
    Dim kondInfo As Variant, maId As String, zk As String, f As Variant
    Dim hasQty As Boolean, endeOffen As Boolean, fremd As String

    unitText = UCase$(Trim$(CStr(rows(1).Item("MENGENEINHEIT"))))
    Select Case unitText
        Case "", "STD", "H", "STUNDE", "STUNDEN"
            isHours = True
            unitOk = True
        Case "TAG", "TAGE", "PT", "T"
            isHours = False
            unitOk = True
        Case Else
            isHours = True
            unitOk = False
    End Select
    If Not unitOk Then
        plan.AddMessage "", "MENGENEINHEIT", unitText, "WARNUNG", modText.T("IMP_HINWEIS_EINHEIT", vk, unitText)
    End If

    Set v = modMaint.NewRecord()
    For Each r In rows
        For Each f In Array(COL_BEZEICHNUNG, COL_LIEFERANT_ID, COL_KONTIERUNG)
            If Not v.Exists(f) Then
                If Len(CStr(r.Item(f))) > 0 Then v(f) = CStr(r.Item(f))
            End If
        Next f
        If IsEmpty(price) And modMaint.IsNumberValue(r.Item("PREIS")) Then price = r.Item("PREIS")
        If VarType(r.Item(COL_START)) = vbDate Then
            If IsEmpty(startD) Then
                startD = r.Item(COL_START)
            ElseIf r.Item(COL_START) < startD Then
                startD = r.Item(COL_START)
            End If
        End If
        If VarType(r.Item(COL_ENDE)) = vbDate Then
            If Year(r.Item(COL_ENDE)) >= OFFEN_AB_JAHR Then
                endeOffen = True            ' SAP 31.12.9999 = unbefristet: Ende bleibt leer
            ElseIf IsEmpty(endD) Then
                endD = r.Item(COL_ENDE)
            ElseIf r.Item(COL_ENDE) > endD Then
                endD = r.Item(COL_ENDE)
            End If
        End If
        If Len(CStr(r.Item("WAEHRUNG"))) > 0 And UCase$(CStr(r.Item("WAEHRUNG"))) <> "EUR" Then fremd = CStr(r.Item("WAEHRUNG"))
        q = 0
        If modMaint.IsNumberValue(r.Item("MENGE")) Then
            q = r.Item("MENGE")
            hasQty = True
        End If
        If mengeJePerson Then
            qty = qty + q
        ElseIf q > qty Then
            qty = q
        End If
    Next r
    ' fachlich gehoert zu jeder Bestellposition genau eine Person (F4) - mehrere sind auffaellig
    If AnzahlPersonen(rows) >= 2 Then
        plan.AddMessage "", COL_PERNR, "", "WARNUNG", modText.T("IMP_HINWEIS_MEHRERE_PERSONEN", vk, CStr(AnzahlPersonen(rows)))
    End If

    If Len(fremd) > 0 Then
        plan.AddMessage "", "WAEHRUNG", fremd, "WARNUNG", modText.T("IMP_HINWEIS_WAEHRUNG", vk, fremd)
    End If
    If endeOffen Then
        plan.AddMessage "", COL_ENDE, "", "WARNUNG", modText.T("IMP_HINWEIS_ENDE_OFFEN", vk)
    End If
    If Not IsEmpty(startD) And Not IsEmpty(endD) Then
        If endD < startD Then
            plan.AddMessage "", COL_ENDE, modUI.FormatUserDate(endD), "WARNUNG", _
                            modText.T("IMP_HINWEIS_ENDE_VOR_START", vk, modUI.FormatUserDate(startD), modUI.FormatUserDate(endD))
        End If
    End If

    v(COL_SAP_EBELN) = CStr(rows(1).Item(COL_SAP_EBELN))
    v(COL_SAP_EBELP) = CStr(rows(1).Item(COL_SAP_EBELP))
    If Not IsEmpty(startD) Then v(COL_START) = startD
    If Not IsEmpty(endD) Then v(COL_ENDE) = endD
    ' ohne jede Menge bleibt das Budget leer (leere Zellen ueberschreiben keine vorhandenen Werte)
    If isHours Then
        v(COL_ABRECH_EINHEIT) = "STUNDE"
        If hasQty Then v(COL_BUDGET_PT) = qty / stdJePT
    Else
        v(COL_ABRECH_EINHEIT) = "TAG"
        If hasQty Then v(COL_BUDGET_PT) = qty
    End If
    If Not IsEmpty(price) And hasQty Then v(COL_BUDGET_EUR) = qty * price

    ' Vertrag: neu oder Vergleich mit Bestand
    If state("VERTRAG").Exists(vk) Then
        Set existing = state("VERTRAG")(vk)
        vid = CStr(existing(COL_VERTRAG_ID))
        AddCompared plan.Vertraege, vk, v, state("VERTRAG"), vk, _
                    Array(COL_BEZEICHNUNG, COL_LIEFERANT_ID, COL_KONTIERUNG, COL_START, COL_ENDE, COL_ABRECH_EINHEIT, _
                          COL_BUDGET_PT, COL_BUDGET_EUR), Array(COL_VERTRAG_ID, COL_SAP_EBELN, COL_SAP_EBELP)
    Else
        v(COL_VERTRAGSART) = "EXTERN_DL"
        v(COL_STATUS) = "ENTWURF"
        If v.Exists(COL_KONTIERUNG) Then
            v(COL_PROJEKT_ID) = modProjekt.FindProjektForKontierung(CStr(v(COL_KONTIERUNG)), state("MUSTER"))
        End If
        plan.Vertraege.Add Array(AKT_NEU, vk, v, "")
    End If

    ' Tagessatz: neu bei neuem Vertrag oder Vertrag ohne Tagessaetze; sonst nur Hinweis bei Abweichung
    If Not IsEmpty(price) Then
        Set kd = modMaint.NewRecord()
        kd(COL_GUELTIG_AB) = startD
        kd(COL_GUELTIG_BIS) = endD
        If isHours Then
            kd(COL_TAGESSATZ) = price * stdJePT
            kd(COL_STUNDENSATZ) = price
        Else
            kd(COL_TAGESSATZ) = price
        End If
        If Len(vid) = 0 Then
            plan.Konditionen.Add Array(AKT_NEU, vk, kd, "")
        ElseIf Not state("KOND").Exists(vid) Then
            plan.Konditionen.Add Array(AKT_NEU, vk, kd, "")
        Else
            kondInfo = state("KOND")(vid)
            If Not modMaint.ValuesEqual(kondInfo(1), kd(COL_TAGESSATZ)) Then
                plan.AddMessage "", COL_TAGESSATZ, "", "WARNUNG", modText.T("IMP_HINWEIS_SATZ_ABWEICHEND", vk, _
                    modUI.FormatUserNumber(kd(COL_TAGESSATZ)), modUI.FormatUserNumber(kondInfo(1)))
            End If
        End If
    End If

    ' Zuordnungen je Zeile (Person + Vertrag + Gueltig ab)
    For Each r In rows
        pk = modParse.NormKey(r.Item(COL_PERNR))
        ab = r.Item(COL_GUELTIG_AB)
        If VarType(ab) <> vbDate Then ab = startD
        bis = r.Item(COL_GUELTIG_BIS)
        If VarType(bis) <> vbDate Then bis = endD
        Set z = modMaint.NewRecord()
        z("PERSON_KEY") = pk
        z("VERTRAG_KEY") = vk
        z(COL_GUELTIG_AB) = ab
        If VarType(bis) = vbDate Then z(COL_GUELTIG_BIS) = bis
        If mengeJePerson And modMaint.IsNumberValue(r.Item("MENGE")) Then
            If isHours Then z(COL_KONTINGENT_PT) = r.Item("MENGE") / stdJePT Else z(COL_KONTINGENT_PT) = r.Item("MENGE")
        End If
        zk = pk & "|" & vk & "|" & IsoDate(ab)
        If IsEmpty(plan.Find("ZUORDNUNG", zk)) Then
            maId = ""
            If state("MA").Exists(pk) Then maId = CStr(state("MA")(pk)(COL_MA_ID))
            If Len(maId) > 0 And Len(vid) > 0 And state("ZU").Exists(ZuKey(maId, vid, ab)) Then
                Set existing = state("ZU")(ZuKey(maId, vid, ab))
                z(COL_ZUORDNUNG_ID) = CStr(existing(COL_ZUORDNUNG_ID))
                plan.Zuordnungen.Add Array(DiffAction(existing, z, Array(COL_GUELTIG_BIS, COL_KONTINGENT_PT)), zk, z, _
                                           DiffText(existing, z, Array(COL_GUELTIG_BIS, COL_KONTINGENT_PT)))
            Else
                plan.Zuordnungen.Add Array(AKT_NEU, zk, z, "")
            End If
        End If
    Next r
End Sub

' Anzahl verschiedener Personalnummern der Zeilen einer Bestellposition
Private Function AnzahlPersonen(ByVal rows As Collection) As Long
    Dim r As Object, seen As String, pk As String
    seen = "|"
    For Each r In rows
        pk = modParse.NormKey(r.Item(COL_PERNR))
        If InStr(seen, "|" & pk & "|") = 0 Then
            seen = seen & pk & "|"
            AnzahlPersonen = AnzahlPersonen + 1
        End If
    Next r
End Function

' Fuegt einen Eintrag hinzu: NEU, wenn stateKey nicht im Bestand, sonst AENDERN/GLEICH nach Feldvergleich.
' Bei vorhandenen Datensaetzen werden die Schluesselfelder (keepCols) aus dem Bestand uebernommen,
' damit z. B. "00012345" aus der Datei nicht die gespeicherte Personalnummer "12345" ueberschreibt.
Private Sub AddCompared(ByVal target As Collection, ByVal key As String, ByVal rec As Object, ByVal stateDict As Object, _
                        ByVal stateKey As String, ByVal fields As Variant, ByVal keepCols As Variant)
    Dim existing As Object, idCol As Variant
    If Not stateDict.Exists(stateKey) Then
        target.Add Array(AKT_NEU, key, rec, "")
        Exit Sub
    End If
    Set existing = stateDict(stateKey)
    For Each idCol In keepCols
        If existing.Exists(idCol) Then rec(idCol) = existing(idCol)
    Next idCol
    target.Add Array(DiffAction(existing, rec, fields), key, rec, DiffText(existing, rec, fields))
End Sub

Private Function DiffAction(ByVal oldRec As Object, ByVal newRec As Object, ByVal fields As Variant) As String
    If Len(DiffText(oldRec, newRec, fields)) > 0 Then DiffAction = AKT_AENDERN Else DiffAction = AKT_GLEICH
End Function

Private Function DiffText(ByVal oldRec As Object, ByVal newRec As Object, ByVal fields As Variant) As String
    Dim f As Variant, s As String
    For Each f In fields
        If newRec.Exists(f) Then
            If Not modMaint.ValuesEqual(oldRec(f), newRec(f)) Then
                s = s & IIf(Len(s) > 0, "; ", "") & f & ": " & modMaint.ValueText(oldRec(f)) & " -> " & modMaint.ValueText(newRec(f))
            End If
        End If
    Next f
    DiffText = s
End Function

' Bestand, wie er nach einem Commit des Plans aussaehe (fuer Idempotenz-Tests ohne Tabellen).
Public Function StateFromPlan(ByVal plan As clsImportPlan) As Object
    Dim st As Object, it As Variant, rec As Object, n As Long, maIds As Object, vIds As Object, z As Object
    Dim d As Object, kd As Object
    Set st = EmptyState()
    Set maIds = NewDict()
    Set vIds = NewDict()
    Set d = st("LIEF")
    For Each it In plan.Lieferanten
        Set rec = it(2)
        Set d(modParse.NormKey(it(1))) = rec
    Next it
    Set d = st("MA")
    For Each it In plan.Mitarbeiter
        n = n + 1
        Set rec = it(2)
        If Not rec.Exists(COL_MA_ID) Then rec(COL_MA_ID) = "TMA" & n
        If Not rec.Exists(COL_STATUS) Then rec(COL_STATUS) = "AKTIV"
        Set d(CStr(it(1))) = rec
        maIds(CStr(it(1))) = rec(COL_MA_ID)
    Next it
    n = 0
    Set d = st("VERTRAG")
    For Each it In plan.Vertraege
        n = n + 1
        Set rec = it(2)
        If Not rec.Exists(COL_VERTRAG_ID) Then rec(COL_VERTRAG_ID) = "TV" & n
        Set d(CStr(it(1))) = rec
        vIds(CStr(it(1))) = rec(COL_VERTRAG_ID)
    Next it
    Set d = st("KOND")
    For Each it In plan.Konditionen
        Set kd = it(2)
        d(CStr(vIds(CStr(it(1))))) = Array(1, kd(COL_TAGESSATZ), kd(COL_GUELTIG_AB))
    Next it
    n = 0
    Set d = st("ZU")
    For Each it In plan.Zuordnungen
        n = n + 1
        Set z = it(2)
        If Not z.Exists(COL_ZUORDNUNG_ID) Then z(COL_ZUORDNUNG_ID) = "TZ" & n
        Set d(ZuKey(CStr(maIds(CStr(z("PERSON_KEY")))), CStr(vIds(CStr(z("VERTRAG_KEY")))), z(COL_GUELTIG_AB))) = z
    Next it
    Set StateFromPlan = st
End Function

'------------------------------------------------------------------------------
' Schreiben
'------------------------------------------------------------------------------

' Schreibt alle NEU/AENDERN-Eintraege des Plans. Liefert die Zusammenfassung fuer die Anzeige.
Public Function Commit(ByVal plan As clsImportPlan, ByVal importId As String, ByVal state As Object) As String
    Dim tbL As clsTable, tbM As clsTable, tbV As clsTable, tbK As clsTable, tbZ As clsTable, tbA As clsTable
    Dim it As Variant, rec As Object, ids As Variant, i As Long, maIds As Object, vIds As Object, r As Long
    Dim old As Object, z As Object, f As Variant

    modApp.BeginBulk modText.T("FRM_IMPORT")
    modMaint.BeginChanges
    Set maIds = NewDict()
    Set vIds = NewDict()

    ' Lieferanten
    Set tbL = OpenTable(T_LIEFERANT, COL_LIEFERANT_ID)
    For Each it In plan.Lieferanten
        If it(0) <> AKT_GLEICH Then
            Set rec = it(2)
            If it(0) = AKT_NEU Then rec(COL_AKTIV) = True
            modMaint.SaveRecord tbL, T_LIEFERANT, Array(COL_LIEFERANT_ID), rec, modMaint.QUELLE_IMPORT
        End If
    Next it

    ' Mitarbeiter
    Set tbM = OpenTable(T_MITARBEITER, COL_MA_ID)
    ids = NextIdsFor("MITARBEITER", plan.CountOf("MITARBEITER", AKT_NEU))
    i = 0
    For Each it In plan.Mitarbeiter
        Set rec = it(2)
        If it(0) = AKT_NEU Then
            i = i + 1
            rec(COL_MA_ID) = ids(i)
            rec(COL_AKTIV) = True
        End If
        maIds(CStr(it(1))) = rec(COL_MA_ID)
        If it(0) <> AKT_GLEICH Then modMaint.SaveRecord tbM, T_MITARBEITER, Array(COL_MA_ID), rec, modMaint.QUELLE_IMPORT
    Next it

    ' Vertraege (+ fachliche Aenderungshistorie bei Budget/Laufzeit)
    Set tbV = OpenTable(T_VERTRAG, COL_VERTRAG_ID)
    Set tbA = New clsTable
    tbA.Init T_VERTRAGSAENDERUNG
    tbA.Load
    ids = NextIdsFor("VERTRAG", plan.CountOf("VERTRAG", AKT_NEU))
    i = 0
    For Each it In plan.Vertraege
        Set rec = it(2)
        If it(0) = AKT_NEU Then
            i = i + 1
            rec(COL_VERTRAG_ID) = ids(i)
            rec(COL_AKTIV) = True
            rec(COL_VERL_OPTION) = False
        End If
        vIds(CStr(it(1))) = rec(COL_VERTRAG_ID)
        If it(0) <> AKT_GLEICH Then
            rec(COL_IMPORT_ID) = importId
            If it(0) = AKT_AENDERN Then
                Set old = state("VERTRAG")(CStr(it(1)))
                AddChange tbA, old, rec, "BUDGET", Array(COL_BUDGET_PT, COL_BUDGET_EUR), importId
                AddChange tbA, old, rec, "LAUFZEIT", Array(COL_START, COL_ENDE), importId
            End If
            modMaint.SaveRecord tbV, T_VERTRAG, Array(COL_VERTRAG_ID), rec, modMaint.QUELLE_IMPORT
        End If
    Next it

    ' Tagessaetze
    Set tbK = OpenTable(T_KONDITION, COL_KONDITION_ID)
    ids = NextIdsFor("KONDITION", plan.CountOf("KONDITION", AKT_NEU))
    i = 0
    For Each it In plan.Konditionen
        If it(0) = AKT_NEU Then
            i = i + 1
            Set rec = it(2)
            rec(COL_KONDITION_ID) = ids(i)
            rec(COL_VERTRAG_ID) = vIds(CStr(it(1)))
            modMaint.SaveRecord tbK, T_KONDITION, Array(COL_KONDITION_ID), rec, modMaint.QUELLE_IMPORT
        End If
    Next it

    ' Zuordnungen
    Set tbZ = OpenTable(T_ZUORDNUNG, COL_ZUORDNUNG_ID)
    ids = NextIdsFor("ZUORDNUNG", plan.CountOf("ZUORDNUNG", AKT_NEU))
    i = 0
    For Each it In plan.Zuordnungen
        If it(0) <> AKT_GLEICH Then
            Set z = it(2)
            Set rec = modMaint.NewRecord()
            If it(0) = AKT_NEU Then
                i = i + 1
                rec(COL_ZUORDNUNG_ID) = ids(i)
                rec(COL_MA_ID) = maIds(CStr(z("PERSON_KEY")))
                rec(COL_VERTRAG_ID) = vIds(CStr(z("VERTRAG_KEY")))
                rec(COL_GUELTIG_AB) = z(COL_GUELTIG_AB)
                rec(COL_AKTIV) = True
            Else
                rec(COL_ZUORDNUNG_ID) = z(COL_ZUORDNUNG_ID)
            End If
            For Each f In Array(COL_GUELTIG_BIS, COL_KONTINGENT_PT)
                If z.Exists(f) Then rec(f) = z(f)
            Next f
            modMaint.SaveRecord tbZ, T_ZUORDNUNG, Array(COL_ZUORDNUNG_ID), rec, modMaint.QUELLE_IMPORT
        End If
    Next it

    tbL.Flush
    tbM.Flush
    tbV.Flush
    tbA.Flush
    tbK.Flush
    tbZ.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modImportFLM", "Commit", "Import " & importId & ": " & plan.CountAll(AKT_NEU) & " neu, " & _
                   plan.CountAll(AKT_AENDERN) & " geaendert"
    ' Automatische Freigabe der Entwuerfe (Projekt ueber Kontierungsmuster, Verantwortlicher, Status)
    Commit = Summary(plan) & vbLf & modFreigabe.AusfuehrenSicher()   ' Fehler dort brechen den Import nicht ab
End Function

Private Function OpenTable(ByVal tableName As String, ByVal keyCol As String) As clsTable
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    tb.BuildIndex keyCol
    Set OpenTable = tb
End Function

Private Function NextIdsFor(ByVal objekt As String, ByVal n As Long) As Variant
    If n > 0 Then
        NextIdsFor = modIds.NextIds(objekt, n)
    Else
        NextIdsFor = Array()
    End If
End Function

Private Sub AddChange(ByVal tbA As clsTable, ByVal oldRec As Object, ByVal newRec As Object, ByVal art As String, _
                      ByVal fields As Variant, ByVal importId As String)
    Dim f As Variant, altText As String, neuText As String, changed As Boolean, r As Long
    For Each f In fields
        If Not modMaint.ValuesEqual(oldRec(f), newRec(f)) Then changed = True
        altText = altText & IIf(Len(altText) > 0, " / ", "") & modMaint.ValueText(oldRec(f))
        neuText = neuText & IIf(Len(neuText) > 0, " / ", "") & modMaint.ValueText(newRec(f))
    Next f
    If Not changed Then Exit Sub
    r = tbA.AddRow
    tbA.SetValue r, COL_AEND_ID, modIds.NextId("VERTRAGSAENDERUNG")
    tbA.SetValue r, COL_VERTRAG_ID, CStr(newRec(COL_VERTRAG_ID))
    tbA.SetValue r, COL_DATUM, Date
    tbA.SetValue r, COL_ART, art
    tbA.SetValue r, COL_WERT_ALT, altText
    tbA.SetValue r, COL_WERT_NEU, neuText
    tbA.SetValue r, COL_GRUND, modText.T("IMP_GRUND", importId)
    tbA.SetValue r, COL_QUELLE, "IMPORT"
    tbA.SetValue r, COL_ANGELEGT_AM, Now
    tbA.SetValue r, COL_ANGELEGT_VON, modApp.CurrentUser()
End Sub

Public Function Summary(ByVal plan As clsImportPlan) As String
    Summary = modText.T("IMP_ZUSAMMENFASSUNG", plan.RowsRead, plan.ErrorRows(), plan.MessageCount("WARNUNG"), _
        plan.CountOf("LIEFERANT", AKT_NEU), plan.CountOf("LIEFERANT", AKT_AENDERN), _
        plan.CountOf("MITARBEITER", AKT_NEU), plan.CountOf("MITARBEITER", AKT_AENDERN), _
        plan.CountOf("VERTRAG", AKT_NEU), plan.CountOf("VERTRAG", AKT_AENDERN), _
        plan.CountOf("KONDITION", AKT_NEU), _
        plan.CountOf("ZUORDNUNG", AKT_NEU), plan.CountOf("ZUORDNUNG", AKT_AENDERN), plan.CountAll(AKT_GLEICH))
End Function
