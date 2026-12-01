Attribute VB_Name = "modSuche"
'==============================================================================
' modSuche - Globale Suche ueber Mitarbeiter und Projekte (spaeter Vertraege)
'
' Ergebnis: 2D-Array (0-basiert) mit den Spalten
'   0 Typcode (MA / PROJEKT) - fuer das Oeffnen, in der Liste unsichtbar
'   1 Typ (Anzeige)   2 Schluessel   3 Bezeichnung   4 Zusatzinfo
' Gesucht wird ohne Gross-/Kleinschreibung als Teilstring; Personalnummern auch
' ohne fuehrende Nullen.
'==============================================================================
Option Explicit

Public Const TYP_MA As String = "MA"
Public Const TYP_PROJEKT As String = "PROJEKT"
Public Const TYP_VERTRAG As String = "VERTRAG"
Private Const MAX_TREFFER As Long = 500

Public Function Search(ByVal text As String, ByVal inclMa As Boolean, ByVal inclProjekt As Boolean, _
                       ByVal inclVertrag As Boolean, ByVal inclInactive As Boolean) As Variant
    Dim hits As Collection, a() As Variant, i As Long, j As Long
    text = Trim$(text)
    Set hits = New Collection
    If Len(text) = 0 Then Exit Function
    If inclMa Then SearchMitarbeiter text, inclInactive, hits
    If inclProjekt Then SearchProjekte text, inclInactive, hits
    If inclVertrag Then SearchVertraege text, inclInactive, hits
    If hits.Count = 0 Then Exit Function
    ReDim a(0 To hits.Count - 1, 0 To 4)
    For i = 1 To hits.Count
        For j = 0 To 4
            a(i - 1, j) = hits(i)(j)
        Next j
    Next i
    Search = a
End Function

Private Function Matches(ByVal text As String, ParamArray fields() As Variant) As Boolean
    Dim i As Long
    For i = LBound(fields) To UBound(fields)
        If InStr(1, CStr(fields(i)), text, vbTextCompare) > 0 Then
            Matches = True
            Exit Function
        End If
    Next i
End Function

Private Sub SearchMitarbeiter(ByVal text As String, ByVal inclInactive As Boolean, ByVal hits As Collection)
    Dim tb As clsTable, r As Long, nm As String, pernrKey As String, info As String
    pernrKey = modParse.NormKey(text)
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    For r = 1 To tb.RowCount
        If hits.Count >= MAX_TREFFER Then Exit Sub
        If inclInactive Or modMitarbeiter.IsActiveRecord(tb.Value(r, COL_AKTIV), tb.Value(r, COL_STATUS)) Then
            nm = modMitarbeiter.DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME))
            If Matches(text, tb.Value(r, COL_MA_ID), tb.Value(r, COL_PERNR), nm, _
                       CStr(tb.Value(r, COL_VORNAME)) & " " & CStr(tb.Value(r, COL_NACHNAME)), _
                       tb.Value(r, COL_OE), tb.Value(r, COL_KOSTENSTELLE), tb.Value(r, COL_LIEFERANT_ID)) _
               Or (Len(pernrKey) > 0 And modParse.NormKey(tb.Value(r, COL_PERNR)) = pernrKey) Then
                info = CStr(tb.Value(r, COL_MA_ART))
                If Len(CStr(tb.Value(r, COL_PERNR))) > 0 Then info = info & " / " & tb.Value(r, COL_PERNR)
                If Len(CStr(tb.Value(r, COL_LIEFERANT_ID))) > 0 Then info = info & " / " & tb.Value(r, COL_LIEFERANT_ID)
                If CStr(tb.Value(r, COL_STATUS)) <> "AKTIV" Then info = info & " / " & tb.Value(r, COL_STATUS)
                hits.Add Array(TYP_MA, modText.T("SUCHE_TYP_MA"), CStr(tb.Value(r, COL_MA_ID)), nm, info)
            End If
        End If
    Next r
End Sub

Private Sub SearchProjekte(ByVal text As String, ByVal inclInactive As Boolean, ByVal hits As Collection)
    Dim tb As clsTable, tbK As clsTable, r As Long, kont As Object, id As String, info As String
    Set kont = CreateObject("Scripting.Dictionary")
    kont.CompareMode = vbTextCompare
    Set tbK = New clsTable
    tbK.Init T_KONTIERUNG
    tbK.Load
    For r = 1 To tbK.RowCount
        id = CStr(tbK.Value(r, COL_PROJEKT_ID))
        kont(id) = kont(id) & IIf(Len(kont(id)) > 0, ", ", "") & tbK.Value(r, COL_KONTIERUNG)
    Next r

    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    For r = 1 To tb.RowCount
        If hits.Count >= MAX_TREFFER Then Exit Sub
        id = CStr(tb.Value(r, COL_PROJEKT_ID))
        If inclInactive Or (Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) _
                            And CStr(tb.Value(r, COL_STATUS)) <> "ABGESCHLOSSEN") Then
            If Matches(text, id, tb.Value(r, COL_PROJEKTNAME), tb.Value(r, COL_VERANTWORTLICHER), CStr(kont(id))) Then
                info = CStr(tb.Value(r, COL_STATUS))
                If Len(kont(id)) > 0 Then info = info & " / " & kont(id)
                hits.Add Array(TYP_PROJEKT, modText.T("SUCHE_TYP_PROJEKT"), id, CStr(tb.Value(r, COL_PROJEKTNAME)), info)
            End If
        End If
    Next r
End Sub

Private Sub SearchVertraege(ByVal text As String, ByVal inclInactive As Boolean, ByVal hits As Collection)
    Dim tb As clsTable, tbZ As clsTable, r As Long, ma As Object, names As Object, id As String, info As String
    Set names = modVertrag.MaNames()
    Set ma = CreateObject("Scripting.Dictionary")
    ma.CompareMode = vbTextCompare
    Set tbZ = New clsTable
    tbZ.Init T_ZUORDNUNG
    tbZ.Load
    For r = 1 To tbZ.RowCount
        If Not (VarType(tbZ.Value(r, COL_AKTIV)) = vbBoolean And tbZ.Value(r, COL_AKTIV) = False) Then
            id = CStr(tbZ.Value(r, COL_VERTRAG_ID))
            ma(id) = ma(id) & " " & names(CStr(tbZ.Value(r, COL_MA_ID)))
        End If
    Next r

    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    For r = 1 To tb.RowCount
        If hits.Count >= MAX_TREFFER Then Exit Sub
        id = CStr(tb.Value(r, COL_VERTRAG_ID))
        If inclInactive Or Not modVertrag.IsClosedStatus(tb.Value(r, COL_STATUS)) Then
            If Matches(text, id, tb.Value(r, COL_VERTRAGSNR), tb.Value(r, COL_BEZEICHNUNG), tb.Value(r, COL_SAP_EBELN), _
                       tb.Value(r, COL_PROJEKT_ID), tb.Value(r, COL_LIEFERANT_ID), tb.Value(r, COL_KONTIERUNG), CStr(ma(id))) Then
                info = CStr(tb.Value(r, COL_STATUS)) & " / " & tb.Value(r, COL_PROJEKT_ID)
                If Len(CStr(tb.Value(r, COL_LIEFERANT_ID))) > 0 Then info = info & " / " & tb.Value(r, COL_LIEFERANT_ID)
                If IsDate(tb.Value(r, COL_ENDE)) Then info = info & " / bis " & modUI.FormatUserDate(tb.Value(r, COL_ENDE))
                hits.Add Array(TYP_VERTRAG, modText.T("SUCHE_TYP_VERTRAG"), id, CStr(tb.Value(r, COL_BEZEICHNUNG)), info)
            End If
        End If
    Next r
End Sub
