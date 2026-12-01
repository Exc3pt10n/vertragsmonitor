Attribute VB_Name = "modProjekt"
'==============================================================================
' modProjekt - Fachlogik Projekte und Kontierungsmuster (docs Kap. 9.1)
'
' Ein Projekt besitzt Kontierungsmuster (tbl_Kontierung), ueber die CATS-Buchungen
' und Vertraege dem Projekt zugeordnet werden. Ein Muster gehoert genau einem Projekt.
' Kontierungen werden als Collection von Array(KONTIERUNG, KONT_TYP, PRIORITAET) uebergeben.
'==============================================================================
Option Explicit

Public Const STATUS_LISTE As String = "PLANUNG,AKTIV,ABGESCHLOSSEN"
Public Const KONT_TYP_LISTE As String = "PSP,AUFTRAG,KST"
Public Const PRIO_DEFAULT As Long = 10

' Projekt als Datensatz oder Nothing.
Public Function LoadProjekt(ByVal projektId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    tb.BuildIndex COL_PROJEKT_ID
    r = tb.FindRow(projektId)
    If r > 0 Then Set LoadProjekt = modMaint.RecordFromRow(tb, r)
End Function

Public Function ProjektExists(ByVal projektId As String) As Boolean
    ProjektExists = Not (LoadProjekt(projektId) Is Nothing)
End Function

' Kontierungsmuster eines Projekts, sortiert nach Prioritaet.
Public Function LoadKontierungen(ByVal projektId As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection, cP As Long, cK As Long, cT As Long, cPr As Long
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_KONTIERUNG
    tb.Load
    cP = tb.ColIndex(COL_PROJEKT_ID)
    cK = tb.ColIndex(COL_KONTIERUNG)
    cT = tb.ColIndex(COL_KONT_TYP)
    cPr = tb.ColIndex(COL_PRIORITAET)
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.ValueAt(r, cP)), projektId, vbTextCompare) = 0 Then
            InsertByPrio res, Array(CStr(tb.ValueAt(r, cK)), CStr(tb.ValueAt(r, cT)), tb.ValueAt(r, cPr))
        End If
    Next r
    Set LoadKontierungen = res
End Function

Private Sub InsertByPrio(ByVal res As Collection, ByVal item As Variant)
    Dim i As Long
    For i = 1 To res.Count
        If Val(CStr(item(2))) < Val(CStr(res(i)(2))) Then
            res.Add item, Before:=i
            Exit Sub
        End If
    Next i
    res.Add item
End Sub

' Liste fuer Auswahldialoge: 2D-Array (0-basiert) mit ID, Name, Status, Verantwortlich; Empty wenn leer.
Public Function ListProjekte() As Variant
    Dim tb As clsTable, r As Long, n As Long, a() As Variant, cA As Long
    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    cA = tb.ColIndex(COL_AKTIV)
    For r = 1 To tb.RowCount
        If IsActive(tb.ValueAt(r, cA)) Then n = n + 1
    Next r
    If n = 0 Then
        ListProjekte = Empty
        Exit Function
    End If
    ReDim a(0 To n - 1, 0 To 3)
    n = 0
    For r = 1 To tb.RowCount
        If IsActive(tb.ValueAt(r, cA)) Then
            a(n, 0) = CStr(tb.Value(r, COL_PROJEKT_ID))
            a(n, 1) = CStr(tb.Value(r, COL_PROJEKTNAME))
            a(n, 2) = CStr(tb.Value(r, COL_STATUS))
            a(n, 3) = CStr(tb.Value(r, COL_VERANTWORTLICHER))
            n = n + 1
        End If
    Next r
    ListProjekte = a
End Function

' Leeres AKTIV gilt als aktiv; nur ein ausdrueckliches FALSCH blendet aus.
Private Function IsActive(ByVal v As Variant) As Boolean
    IsActive = Not (VarType(v) = vbBoolean And v = False)
End Function

' Fachliche Pruefung. Liefert Meldungen (leer = in Ordnung).
Public Function ValidateProjekt(ByVal rec As Object, ByVal kont As Collection, ByVal isNew As Boolean) As Collection
    Dim errs As Collection, id As String, tbK As clsTable, r As Long, k As Variant, seen As Object
    Dim owner As String, e As Variant

    Set errs = New Collection
    id = Trim$(CStr(rec(COL_PROJEKT_ID)))
    If Len(id) = 0 Then
        errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_PROJEKT_ID"))
    ElseIf isNew And ProjektExists(id) Then
        errs.Add modText.T("VAL_EINDEUTIG", modText.T("LBL_PROJEKT"), id)
    ElseIf Not isNew And Not ProjektExists(id) Then
        errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_PROJEKT"), id)
    End If
    If modMaint.IsBlankValue(rec(COL_PROJEKTNAME)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_PROJEKTNAME"))
    If InStr(1, "," & STATUS_LISTE & ",", "," & CStr(rec(COL_STATUS)) & ",", vbBinaryCompare) = 0 Then
        errs.Add modText.T("VAL_LISTE", modText.T("LBL_STATUS"), CStr(rec(COL_STATUS)))
    End If
    If Not IsEmpty(rec(COL_BUDGET_EUR)) Then
        If Not modMaint.IsNumberValue(rec(COL_BUDGET_EUR)) Then
            errs.Add modText.T("VAL_ZAHL", modText.T("LBL_BUDGET_EUR"))
        ElseIf rec(COL_BUDGET_EUR) < 0 Then
            errs.Add modText.T("VAL_NICHT_NEGATIV", modText.T("LBL_BUDGET_EUR"))
        End If
    End If

    ' Kontierungsmuster: eindeutig in der Liste und keinem anderen Projekt zugeordnet
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    Set tbK = New clsTable
    tbK.Init T_KONTIERUNG
    tbK.Load
    tbK.BuildIndex COL_KONTIERUNG
    For Each e In kont
        k = Trim$(CStr(e(0)))
        If Len(k) = 0 Then
            errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_KONTIERUNG"))
        ElseIf seen.Exists(k) Then
            errs.Add modText.T("VAL_KONT_DOPPELT", k)
        Else
            seen.Add k, True
            r = tbK.FindRow(k)
            If r > 0 Then
                owner = CStr(tbK.Value(r, COL_PROJEKT_ID))
                If StrComp(owner, id, vbTextCompare) <> 0 Then errs.Add modText.T("VAL_KONT_ANDERES_PROJEKT", k, owner)
            End If
        End If
        If InStr(1, "," & KONT_TYP_LISTE & ",", "," & CStr(e(1)) & ",", vbBinaryCompare) = 0 Then
            errs.Add modText.T("VAL_LISTE", modText.T("LBL_KONTIERUNG"), CStr(e(1)))
        End If
        If Not modMaint.IsNumberValue(e(2)) Then errs.Add modText.T("VAL_GANZZAHL", modText.T("LBL_PRIORITAET"))
    Next e

    Dim t As Variant
    For Each t In modMaint.ValidateTypes(T_PROJEKT, rec)
        errs.Add t
    Next t
    Set ValidateProjekt = errs
End Function

' Speichert Projekt und Kontierungsmuster. Liefert Validierungsmeldungen; leer = gespeichert.
Public Function SaveProjekt(ByVal rec As Object, ByVal kont As Collection, ByVal isNew As Boolean) As Collection
    Dim errs As Collection, tbP As clsTable, tbK As clsTable, id As String, r As Long
    Dim wanted As Object, e As Variant, kr As Object, cP As Long, cK As Long

    rec(COL_PROJEKT_ID) = Trim$(CStr(rec(COL_PROJEKT_ID)))
    Set errs = ValidateProjekt(rec, kont, isNew)
    If errs.Count > 0 Then
        Set SaveProjekt = errs
        Exit Function
    End If
    id = rec(COL_PROJEKT_ID)
    If isNew Then rec(COL_AKTIV) = True

    modApp.BeginBulk
    modMaint.BeginChanges

    Set tbP = New clsTable
    tbP.Init T_PROJEKT
    tbP.Load
    tbP.BuildIndex COL_PROJEKT_ID
    modMaint.SaveRecord tbP, T_PROJEKT, Array(COL_PROJEKT_ID), rec, modMaint.QUELLE_FORM

    ' Kontierungen abgleichen: entfernte loeschen, neue/geaenderte speichern
    Set wanted = CreateObject("Scripting.Dictionary")
    wanted.CompareMode = vbTextCompare
    For Each e In kont
        wanted(Trim$(CStr(e(0)))) = e
    Next e
    Set tbK = New clsTable
    tbK.Init T_KONTIERUNG
    tbK.Load
    tbK.BuildIndex COL_KONTIERUNG
    cP = tbK.ColIndex(COL_PROJEKT_ID)
    cK = tbK.ColIndex(COL_KONTIERUNG)
    For r = 1 To tbK.RowCount
        If Not tbK.IsDeleted(r) Then
            If StrComp(CStr(tbK.ValueAt(r, cP)), id, vbTextCompare) = 0 Then
                If Not wanted.Exists(CStr(tbK.ValueAt(r, cK))) Then
                    modMaint.DeleteRecord tbK, T_KONTIERUNG, r, CStr(tbK.ValueAt(r, cK)), modMaint.QUELLE_FORM
                End If
            End If
        End If
    Next r
    For Each e In kont
        Set kr = modMaint.NewRecord()
        kr(COL_KONTIERUNG) = Trim$(CStr(e(0)))
        kr(COL_KONT_TYP) = CStr(e(1))
        kr(COL_PRIORITAET) = CLng(e(2))
        kr(COL_PROJEKT_ID) = id
        modMaint.SaveRecord tbK, T_KONTIERUNG, Array(COL_KONTIERUNG), kr, modMaint.QUELLE_FORM
    Next e

    tbP.Flush
    tbK.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modProjekt", "SaveProjekt", "Projekt gespeichert: " & id
    Set SaveProjekt = errs
End Function

'------------------------------------------------------------------------------
' Projekt zu einem Kontierungsobjekt (PSP-Element) ueber die Kontierungsmuster
'------------------------------------------------------------------------------

' Alle Muster: Collection von Array(Muster, PROJEKT_ID, PRIORITAET)
Public Function LoadKontierungsmuster() As Collection
    Dim tb As clsTable, r As Long, res As Collection, prio As Double
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_KONTIERUNG
    tb.Load
    For r = 1 To tb.RowCount
        prio = PRIO_DEFAULT
        If modMaint.IsNumberValue(tb.Value(r, COL_PRIORITAET)) Then prio = tb.Value(r, COL_PRIORITAET)
        res.Add Array(CStr(tb.Value(r, COL_KONTIERUNG)), CStr(tb.Value(r, COL_PROJEKT_ID)), prio)
    Next r
    Set LoadKontierungsmuster = res
End Function

' Projekt fuer eine Kontierung: passendes Muster mit der kleinsten Prioritaet; bei gleicher
' Prioritaet gewinnt ein exakter Treffer, sonst das erste Muster. "" = kein Treffer.
Public Function FindProjektForKontierung(ByVal kontierung As String, ByVal muster As Collection) As String
    Dim m As Variant, best As Variant, found As Boolean, exact As Boolean, bestExact As Boolean
    kontierung = Trim$(kontierung)
    If Len(kontierung) = 0 Then Exit Function
    For Each m In muster
        If PatternMatches(kontierung, CStr(m(0))) Then
            exact = (StrComp(kontierung, CStr(m(0)), vbTextCompare) = 0)
            If Not found Then
                best = m
                bestExact = exact
                found = True
            ElseIf m(2) < best(2) Or (m(2) = best(2) And exact And Not bestExact) Then
                best = m
                bestExact = exact
            End If
        End If
    Next m
    If found Then FindProjektForKontierung = CStr(best(1))
End Function

' Muster mit * als Platzhalter; alle anderen Zeichen woertlich (auch # ? [ ]), ohne Gross-/Kleinschreibung.
Public Function PatternMatches(ByVal text As String, ByVal pattern As String) As Boolean
    Dim i As Long, ch As String, p As String
    For i = 1 To Len(pattern)
        ch = Mid$(pattern, i, 1)
        Select Case ch
            Case "*": p = p & "*"
            Case "#", "?", "[": p = p & "[" & ch & "]"
            Case Else: p = p & UCase$(ch)
        End Select
    Next i
    PatternMatches = (UCase$(Trim$(text)) Like p)
End Function
