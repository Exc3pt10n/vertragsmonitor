Attribute VB_Name = "modFcOverride"
'==============================================================================
' modFcOverride - Manuelle Forecast-Anpassungen (tbl_ForecastOverride, docs Kap. 4 frmForecastOverride, 13.10)
'
' Arten:  RATE          feste Rate in PT je Arbeitstag
'         END_PT        erwartete PT am Vertragsende (Rest wird auf die Restmonate verteilt)
'         ENDE_EINSATZ  Datum, ab dem keine Leistung mehr erwartet wird
' Eine Anpassung wirkt, solange GUELTIG_BIS >= Datenstand; danach laeuft sie automatisch aus.
' Je Vertrag und Art ist hoechstens eine (zum Datenstand) aktive Anpassung erlaubt. Bezugstag fuer
' "aktiv" ist ueberall der Datenstand wie in der Berechnung; "gueltig bis" muss bei der Eingabe >= heute sein.
'==============================================================================
Option Explicit

Public Const ART_RATE As String = "RATE"
Public Const ART_END_PT As String = "END_PT"
Public Const ART_ENDE_EINSATZ As String = "ENDE_EINSATZ"
Public Const MIN_BEGRUENDUNG As Long = 10

Public Function Arten() As Variant
    Arten = Array(ART_RATE, ART_END_PT, ART_ENDE_EINSATZ)
End Function

Public Function LoadOverrides(ByVal vertragId As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_FORECASTOVERRIDE
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId Then res.Add modMaint.RecordFromRow(tb, r)
    Next r
    Set LoadOverrides = res
End Function

' Anzeige: 2D-Array (0-basiert) ID, Art, Wert, Gueltig bis, Status, Begruendung; Empty = keine
' stichtag = Datenstand (wie in der Berechnung)
Public Function ListForDisplay(ByVal vertragId As String, ByVal stichtag As Date) As Variant
    Dim c As Collection, o As Object, a() As Variant, i As Long
    Set c = LoadOverrides(vertragId)
    If c.Count = 0 Then Exit Function
    ReDim a(0 To c.Count - 1, 0 To 5)
    For Each o In c
        a(i, 0) = CStr(o(COL_OVERRIDE_ID))
        a(i, 1) = CStr(o(COL_ART))
        a(i, 2) = WertText(CStr(o(COL_ART)), o(COL_WERT))
        a(i, 3) = modUI.FormatUserDate(o(COL_GUELTIG_BIS))
        If IsActive(o, stichtag) Then a(i, 4) = modText.T("FO_AKTIV") Else a(i, 4) = modText.T("FO_ABGELAUFEN")
        a(i, 5) = CStr(o(COL_BEGRUENDUNG))
        i = i + 1
    Next o
    ListForDisplay = a
End Function

' WERT nach Art: Zahl fuer RATE/END_PT, Datum fuer ENDE_EINSATZ (die Zelle kann das Format einer frueheren
' Zeile behalten, dann kommt z. B. eine Zahl als Datum zurueck). Unbrauchbar -> Empty.
Public Function NormWert(ByVal art As String, ByVal wert As Variant) As Variant
    NormWert = Empty
    If IsEmpty(wert) Or IsNull(wert) Or IsError(wert) Then Exit Function
    If UCase$(art) = ART_ENDE_EINSATZ Then
        If VarType(wert) = vbDate Then
            NormWert = wert
        ElseIf modMaint.IsNumberValue(wert) Then
            NormWert = CDate(wert)
        End If
    Else
        If VarType(wert) = vbDate Then
            NormWert = CDbl(wert)
        ElseIf modMaint.IsNumberValue(wert) Then
            NormWert = CDbl(wert)
        End If
    End If
End Function

Public Function WertText(ByVal art As String, ByVal wert As Variant) As String
    wert = NormWert(art, wert)
    If art = ART_ENDE_EINSATZ Then
        WertText = modUI.FormatUserDate(wert)
    ElseIf art = ART_RATE Then
        WertText = modUI.FormatUserNumber(wert, 4)
    Else
        WertText = modUI.FormatUserNumber(wert, 2)
    End If
End Function

Public Function IsActive(ByVal o As Object, ByVal stichtag As Date) As Boolean
    If VarType(o(COL_GUELTIG_BIS)) <> vbDate Then
        IsActive = True
    Else
        IsActive = (o(COL_GUELTIG_BIS) >= stichtag)
    End If
End Function

Public Function NewOverride(ByVal vertragId As String, ByVal art As String, ByVal wert As Variant, _
                            ByVal gueltigBis As Variant, ByVal begruendung As String) As Object
    Dim rec As Object
    Set rec = modMaint.NewRecord()
    rec(COL_VERTRAG_ID) = vertragId
    rec(COL_ART) = UCase$(Trim$(art))
    rec(COL_WERT) = wert
    rec(COL_GUELTIG_BIS) = gueltigBis
    rec(COL_BEGRUENDUNG) = Trim$(begruendung)
    Set NewOverride = rec
End Function

' Pruefung ohne Tabellenzugriff. vertrag: Datensatz des Vertrags (START/ENDE); heute: "gueltig bis" muss
' mindestens heute sein; stichtag: Datenstand fuer "bereits aktive Anpassung derselben Art".
Public Function Validate(ByVal rec As Object, ByVal vorhandene As Collection, ByVal vertrag As Object, _
                         ByVal heute As Date, ByVal stichtag As Date) As Collection
    Dim errs As Collection, art As String, w As Variant, o As Object, ownId As String
    Set errs = New Collection
    art = CStr(rec(COL_ART))
    w = rec(COL_WERT)
    Select Case art
        Case ART_RATE, ART_END_PT
            If Not modMaint.IsNumberValue(w) Then
                errs.Add modText.T("FO_ERR_ZAHL")
            ElseIf w < 0 Then
                errs.Add modText.T("FO_ERR_ZAHL")
            End If
        Case ART_ENDE_EINSATZ
            If VarType(w) <> vbDate Then
                errs.Add modText.T("FO_ERR_DATUM")
            ElseIf VarType(vertrag(COL_START)) = vbDate And VarType(vertrag(COL_ENDE)) = vbDate Then
                If w < vertrag(COL_START) Or w > vertrag(COL_ENDE) Then errs.Add modText.T("FO_ERR_DATUM_LAUFZEIT")
            End If
        Case Else
            errs.Add modText.T("FO_ERR_ART")
    End Select
    If VarType(rec(COL_GUELTIG_BIS)) <> vbDate Then
        errs.Add modText.T("FO_ERR_GUELTIG")
    ElseIf rec(COL_GUELTIG_BIS) < heute Then
        errs.Add modText.T("FO_ERR_GUELTIG")
    End If
    If Len(CStr(rec(COL_BEGRUENDUNG))) < MIN_BEGRUENDUNG Then errs.Add modText.T("FO_ERR_BEGRUENDUNG", CStr(MIN_BEGRUENDUNG))
    If rec.Exists(COL_OVERRIDE_ID) Then ownId = CStr(rec(COL_OVERRIDE_ID))
    For Each o In vorhandene
        If CStr(o(COL_OVERRIDE_ID)) <> ownId And CStr(o(COL_ART)) = art And IsActive(o, stichtag) Then
            errs.Add modText.T("FO_ERR_DOPPELT", CStr(o(COL_OVERRIDE_ID)), art)
        End If
    Next o
    Set Validate = errs
End Function

' Speichert eine neue Anpassung (Audit, Aenderungsprotokoll). Liefert die Fehler (leer = gespeichert).
Public Function Save(ByVal rec As Object) As Collection
    Dim errs As Collection, tb As clsTable, vertrag As Object
    Set vertrag = modVertrag.LoadVertrag(CStr(rec(COL_VERTRAG_ID)))
    If vertrag Is Nothing Then
        Set errs = New Collection
        errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), CStr(rec(COL_VERTRAG_ID)))
        Set Save = errs
        Exit Function
    End If
    Set errs = Validate(rec, LoadOverrides(CStr(rec(COL_VERTRAG_ID))), vertrag, Date, modCalc.CurrentDatenstand())
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_FORECASTOVERRIDE
    tb.Load
    tb.BuildIndex COL_OVERRIDE_ID
    rec(COL_OVERRIDE_ID) = modIds.NextId("FC_OVERRIDE")
    modMaint.SaveRecord tb, T_FORECASTOVERRIDE, Array(COL_OVERRIDE_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modFcOverride", "Save", CStr(rec(COL_OVERRIDE_ID)) & " " & CStr(rec(COL_VERTRAG_ID)) & " " & CStr(rec(COL_ART))
    Set Save = errs
End Function

Public Sub Delete(ByVal overrideId As String)
    Dim tb As clsTable, r As Long
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_FORECASTOVERRIDE
    tb.Load
    tb.BuildIndex COL_OVERRIDE_ID
    r = tb.FindRow(overrideId)
    If r > 0 Then
        modMaint.DeleteRecord tb, T_FORECASTOVERRIDE, r, overrideId, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

' Aktuelle Kennzahlen des Vertrags aus tbl_Kennzahl (Nothing, wenn noch nicht berechnet)
Public Function CurrentKennzahl(ByVal vertragId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_KENNZAHL
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId Then
            Set CurrentKennzahl = modMaint.RecordFromRow(tb, r)
            Exit Function
        End If
    Next r
End Function
