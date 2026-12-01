Attribute VB_Name = "modImportCATS"
'==============================================================================
' modImportCATS - Import CATS-Einzelbuchungen mit Periodenersatz (docs Kap. 12)
' Spezifikation und Erwartungswerte: tools/reference_cats.py
'
'   LoadExisting data, n, ci                 ' Bestand tbl_CATS als Array
'   SuggestPeriod records, von, bis           ' Zeitraum aus der Datei (Monatsgrenzen)
'   Analyze records, plan, von, bis, data, n, ci, st, r4, r5, filter, stichtag
'                                             ' -> plan.Data = neuer Gesamtinhalt (zugeordnet, bewertet)
'   Commit plan, importId                     ' schreibt tbl_CATS und tbl_CATS_Monat
'   Neuzuordnen                               ' Regelkaskade auf den gesamten Bestand (nach Klaerungen)
'
' Periodenersatz: Alle Buchungen im Zeitraum werden durch die Buchungen der Datei ersetzt; ein
' zweiter Import derselben Datei ergibt denselben Bestand (Idempotenz). Die Zuordnung laeuft immer
' ueber den ganzen Bestand, damit R5 (Restbudget) unabhaengig von der Importreihenfolge ist.
'==============================================================================
Option Explicit

Private Const LUECKE_TAGE As Long = 7      ' Warnung, wenn die Datei den Zeitraum am Anfang/Ende so viele Tage nicht abdeckt

Public Const IMPORT_TYP As String = "CATS"
Public Const MAX_STD_JE_BUCHUNG As Double = 16

'------------------------------------------------------------------------------
' Bestand
'------------------------------------------------------------------------------

' Liest tbl_CATS; data hat eine Zusatzspalte (ci.Count + 1) fuer die Excel-Zeile der Importdatei.
Public Sub LoadExisting(ByRef data As Variant, ByRef n As Long, ByRef ci As Object)
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init T_CATS
    tb.Load
    Set ci = modCatsZuord.ColumnIndex(tb)
    data = tb.ToArray(1)
    n = tb.LiveCount
End Sub

'------------------------------------------------------------------------------
' Analyse
'------------------------------------------------------------------------------

' Vorschlag fuer den Zeitraum: erster Tag des Monats der fruehesten bis letzter Tag des Monats der
' spaetesten Buchung. False, wenn keine Buchung ein Datum hat.
Public Function SuggestPeriod(ByVal records As Collection, ByRef von As Date, ByRef bis As Date) As Boolean
    Dim rec As Object, d As Date, found As Boolean, lo As Date, hi As Date
    For Each rec In records
        If VarType(rec.Item(COL_DATUM)) = vbDate Then
            d = rec.Item(COL_DATUM)
            If Not found Then
                lo = d
                hi = d
                found = True
            Else
                If d < lo Then lo = d
                If d > hi Then hi = d
            End If
        End If
    Next rec
    If found Then
        von = DateSerial(Year(lo), Month(lo), 1)
        bis = DateSerial(Year(hi), Month(hi) + 1, 0)
    End If
    SuggestPeriod = found
End Function

Public Sub Analyze(ByVal records As Collection, ByVal plan As clsImportPlan, ByVal von As Date, ByVal bis As Date, _
                   ByRef existing As Variant, ByVal existingN As Long, ByVal ci As Object, ByVal st As Object, _
                   ByVal r4 As Boolean, ByVal r5 As Boolean, ByVal statusFilter As String, ByVal stichtag As Date)
    Dim filt As Object, x As Variant, rec As Object, kept As Collection, unknown As Object, h As Double
    Dim unitText As String, unitOk As Boolean, isDays As Boolean, pk As String, d As Date
    Dim lo As Date, hi As Date, first As Boolean, archivBis As Long, verdichtet As Long
    Dim gefiltert As Long, ausserhalb As Long, ersetzt As Long, n As Long, i As Long, j As Long, nc As Long
    Dim data() As Variant, cD As Long, cSrc As Long, per As Long, stdDefault As Double
    Dim stdNeu As Double, stdZu As Double, offen As Long, m As Variant, vid As String, offene As Object, k As String

    stdDefault = st("STD")
    nc = ci.Count + 1
    cSrc = nc
    cD = ci(COL_DATUM)

    ' Statusfilter: Liste mit Komma oder |
    Set filt = CreateObject("Scripting.Dictionary")
    For Each x In Split(Replace(statusFilter, "|", ","), ",")
        If Len(Trim$(CStr(x))) > 0 Then filt(Trim$(CStr(x))) = True
    Next x

    ' 1. Zeilen der Datei pruefen (Monate bis CATS_ARCHIV_BIS sind verdichtet und werden nicht mehr importiert)
    archivBis = modCatsArchiv.VerdichtetBis()
    Set kept = New Collection
    Set unknown = CreateObject("Scripting.Dictionary")
    For Each rec In records
        If filt.Count > 0 And rec.Exists(COL_CATS_STATUS) And Not filt.Exists(CStr(rec.Item(COL_CATS_STATUS))) Then
            gefiltert = gefiltert + 1
        ElseIf rec.Item(COL_DATUM) < von Or rec.Item(COL_DATUM) > bis Then
            ausserhalb = ausserhalb + 1
        ElseIf modCatsArchiv.IstArchiviert(modCalendar.Periode(rec.Item(COL_DATUM)), archivBis) Then
            verdichtet = verdichtet + 1
        Else
            unitText = ""
            If rec.Exists("EINHEIT") Then unitText = UCase$(Trim$(CStr(rec.Item("EINHEIT"))))
            unitOk = True
            isDays = False
            Select Case unitText
                Case "", "STD", "H", "STUNDE", "STUNDEN"
                Case "TAG", "TAGE", "PT", "T": isDays = True
                Case Else: unitOk = False
            End Select
            If Not unitOk Then
                plan.AddMessage rec.Item("_ROW"), "EINHEIT", unitText, "WARNUNG", modText.T("IMP_CATS_EINHEIT", unitText)
            End If
            h = rec.Item(COL_STUNDEN)
            If isDays Then h = h * stdDefault
            If Abs(h) > MAX_STD_JE_BUCHUNG Then
                plan.AddMessage rec.Item("_ROW"), COL_STUNDEN, modUI.FormatUserNumber(h), "WARNUNG", _
                                modText.T("IMP_CATS_STD_HOCH", modUI.FormatUserNumber(h))
            End If
            d = rec.Item(COL_DATUM)
            If d > stichtag Then
                plan.AddMessage rec.Item("_ROW"), COL_DATUM, modUI.FormatUserDate(d), "WARNUNG", _
                                modText.T("IMP_CATS_ZUKUNFT", modUI.FormatUserDate(d))
            End If
            pk = modParse.NormKey(rec.Item(COL_PERNR))
            If Not st("MA").Exists(pk) And Not unknown.Exists(pk) Then
                unknown(pk) = True
                plan.AddMessage rec.Item("_ROW"), COL_PERNR, CStr(rec.Item(COL_PERNR)), "WARNUNG", _
                                modText.T("IMP_CATS_PERNR_UNBEKANNT", CStr(rec.Item(COL_PERNR)), TextOf(rec, COL_MA_NAME))
            End If
            kept.Add Array(rec, h)
        End If
    Next rec
    If ausserhalb > 0 Then
        plan.AddMessage "", COL_DATUM, "", "WARNUNG", modText.T("IMP_CATS_AUSSERHALB", CStr(ausserhalb), _
                        modUI.FormatUserDate(von), modUI.FormatUserDate(bis))
    End If
    If verdichtet > 0 Then
        plan.AddMessage "", COL_DATUM, "", "WARNUNG", modText.T("IMP_CATS_VERDICHTET", CStr(verdichtet), _
                        modCatsArchiv.PeriodeText(archivBis))
    End If
    ' Deckt die Datei den Zeitraum ab? Sonst loescht der Periodenersatz Buchungen ohne Ersatz (z. B. Wochenexport)
    If kept.Count > 0 Then
        first = True
        For Each x In kept
            d = x(0).Item(COL_DATUM)
            If first Then
                lo = d
                hi = d
                first = False
            Else
                If d < lo Then lo = d
                If d > hi Then hi = d
            End If
        Next x
        If lo - von > LUECKE_TAGE Or bis - hi > LUECKE_TAGE Then
            plan.AddMessage "", COL_DATUM, "", "WARNUNG", modText.T("IMP_CATS_LUECKE", modUI.FormatUserDate(von), _
                            modUI.FormatUserDate(bis), modUI.FormatUserDate(lo), modUI.FormatUserDate(hi))
        End If
    End If

    ' 2. Neuer Gesamtbestand: Bestand ausserhalb des Zeitraums + Zeilen der Datei
    Set plan.Monate = CreateObject("Scripting.Dictionary")
    For per = modCalendar.Periode(von) To modCalendar.Periode(bis)
        If per Mod 100 >= 1 And per Mod 100 <= 12 Then plan.Monate(per) = Array(0#, 0#, 0#)
    Next per
    n = 0
    For i = 1 To existingN
        If InPeriod(existing(i, cD), von, bis) Then n = n + 1
    Next i
    ersetzt = n
    n = existingN - ersetzt + kept.Count
    If n > 0 Then ReDim data(1 To n, 1 To nc) Else ReDim data(1 To 1, 1 To nc)
    n = 0
    For i = 1 To existingN
        If InPeriod(existing(i, cD), von, bis) Then
            per = modCalendar.Periode(existing(i, cD))
            m = plan.Monate(per)
            m(0) = m(0) + CDbl(existing(i, ci(COL_STUNDEN)))
            plan.Monate(per) = m
        Else
            n = n + 1
            For j = 1 To nc - 1
                data(n, j) = existing(i, j)
            Next j
            data(n, cSrc) = 0
        End If
    Next i
    For Each x In kept
        Set rec = x(0)
        n = n + 1
        data(n, ci(COL_PERNR)) = CStr(rec.Item(COL_PERNR))
        data(n, cD) = rec.Item(COL_DATUM)
        data(n, ci(COL_STUNDEN)) = x(1)
        data(n, ci(COL_KONTIERUNG)) = TextOf(rec, COL_KONTIERUNG)
        data(n, ci(COL_SAP_EBELN)) = TextOf(rec, COL_SAP_EBELN)
        data(n, ci(COL_SAP_EBELP)) = TextOf(rec, COL_SAP_EBELP)
        data(n, ci(COL_LEISTUNGSART)) = TextOf(rec, COL_LEISTUNGSART)
        data(n, ci(COL_CATS_STATUS)) = TextOf(rec, COL_CATS_STATUS)
        data(n, ci(COL_CATS_KEY)) = TextOf(rec, COL_CATS_KEY)
        If ci.Exists(COL_MA_NAME) Then data(n, ci(COL_MA_NAME)) = TextOf(rec, COL_MA_NAME)
        data(n, cSrc) = rec.Item("_ROW")
    Next x

    ' 3. Zuordnung und Bewertung ueber den gesamten Bestand
    modCatsZuord.Assign data, n, ci, st, r4, r5

    ' 4. Kennzahlen der neuen Zeilen
    Set offene = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        If data(i, cSrc) > 0 Then
            h = data(i, ci(COL_STUNDEN))
            vid = CStr(data(i, ci(COL_VERTRAG_ID)))
            per = modCalendar.Periode(data(i, cD))
            m = plan.Monate(per)
            m(1) = m(1) + h
            ' ignorierte Buchungen zaehlen weder als zugeordnet noch als offen (wie Aggregate/Neuzuordnen)
            If vid <> modCatsZuord.V_IGNORIEREN Then
                stdNeu = stdNeu + h
                If modCatsZuord.IsAssigned(vid, st) Then
                    m(2) = m(2) + h
                    stdZu = stdZu + h
                Else
                    offen = offen + 1
                    k = CStr(data(i, ci(COL_PERNR))) & vbTab & CStr(data(i, ci(COL_KONTIERUNG))) & vbTab & _
                        CStr(data(i, ci(COL_ZUORD_REGEL)))
                    offene(k) = offene(k) + h
                End If
            End If
            plan.Monate(per) = m
        End If
    Next i
    For Each x In plan.Monate.Keys
        m = plan.Monate(x)
        If m(1) = 0 And m(0) <> 0 Then
            plan.AddMessage "", COL_DATUM, CStr(x), "WARNUNG", modText.T("IMP_CATS_MONAT_LEER", PeriodText(CLng(x)), _
                            modUI.FormatUserNumber(m(0)))
        End If
    Next x

    plan.Data = data
    Erase data
    plan.DataRows = n
    plan.PeriodeVon = von
    plan.PeriodeBis = bis
    plan.Stats("IMPORT") = kept.Count
    plan.Stats("GEFILTERT") = gefiltert
    plan.Stats("AUSSERHALB") = ausserhalb
    plan.Stats("ERSETZT") = ersetzt
    plan.Stats("STD_NEU") = stdNeu
    plan.Stats("STD_ZUGEORDNET") = stdZu
    plan.Stats("OFFEN") = offen
    plan.Stats("SPALTEN") = nc - 1
    Set plan.Stats("OFFENE") = offene
End Sub

Private Function InPeriod(ByVal v As Variant, ByVal von As Date, ByVal bis As Date) As Boolean
    If VarType(v) = vbDate Then InPeriod = (v >= von And v <= bis)
End Function

Private Function TextOf(ByVal rec As Object, ByVal feld As String) As String
    If rec.Exists(feld) Then TextOf = CStr(rec.Item(feld))
End Function

Public Function PeriodText(ByVal per As Long) As String
    PeriodText = Format$(per Mod 100, "00") & "/" & (per \ 100)
End Function

Public Function Summary(ByVal plan As clsImportPlan) As String
    Dim quote As Double
    If plan.Stats("STD_NEU") <> 0 Then quote = plan.Stats("STD_ZUGEORDNET") / plan.Stats("STD_NEU")
    Summary = modText.T("IMP_CATS_ZUSAMMENFASSUNG", plan.RowsRead, plan.ErrorRows(), plan.MessageCount("WARNUNG"), _
        plan.Stats("GEFILTERT"), plan.Stats("AUSSERHALB"), modUI.FormatUserDate(plan.PeriodeVon), _
        modUI.FormatUserDate(plan.PeriodeBis), plan.Stats("IMPORT"), plan.Stats("ERSETZT"), _
        modUI.FormatUserNumber(plan.Stats("STD_NEU")), modUI.FormatUserNumber(plan.Stats("STD_ZUGEORDNET")), _
        Format$(quote, "0.0%"), plan.Stats("OFFEN"))
End Function

'------------------------------------------------------------------------------
' Schreiben
'------------------------------------------------------------------------------

Public Function Commit(ByVal plan As clsImportPlan, ByVal importId As String) As String
    Dim tb As clsTable, ci As Object, i As Long, st As Object, agg As Object, cSrc As Long, cImp As Long
    Dim step As String

    modApp.BeginBulk modText.T("FRM_IMPORT")
    Set tb = New clsTable
    tb.Init T_CATS
    tb.Load True    ' nur Spalten: der Inhalt wird vollstaendig ersetzt
    Set ci = modCatsZuord.ColumnIndex(tb)
    If tb.ColCount <> plan.Stats("SPALTEN") Then
        modErr.RaiseErr ERR_VALIDATION, "modImportCATS.Commit", "tbl_CATS wurde seit der Pruefung veraendert"
    End If
    cSrc = tb.ColCount + 1
    cImp = ci(COL_IMPORT_ID)
    For i = 1 To plan.DataRows
        If plan.DataValue(i, cSrc) > 0 Then plan.SetDataValue i, cImp, importId
    Next i
    ' Verdichtung vor dem ersten Schreiben berechnen, damit ein Fehler dort nichts halb schreibt
    Set st = modCatsZuord.LoadState()
    Set agg = plan.AggregateData(ci, st)

    On Error GoTo EH
    step = T_CATS
    plan.WriteDataTo tb
    tb.Flush
    Set tb = Nothing
    step = T_CATS_MONAT
    modCatsZuord.WriteMonat agg
    On Error GoTo 0
    modListen.RefreshKlaerung
    modApp.EndBulk
    modLog.LogInfo "modImportCATS", "Commit", "Import " & importId & ": " & plan.Stats("IMPORT") & " Buchungen, " & _
                   plan.Stats("ERSETZT") & " ersetzt"
    Commit = Summary(plan)
    Exit Function
EH:
    ' tbl_CATS kann bereits geschrieben sein: Monatswerte mit "CATS neu zuordnen" neu aufbauen
    modErr.RaiseErr ERR_VALIDATION, "modImportCATS.Commit", modText.T("IMP_CATS_COMMIT_FEHLER", step, Err.Description)
End Function

' Regelkaskade und Bewertung fuer alle Buchungen neu (z. B. nach Pflege von Zuordnungen,
' Kontierungen oder manuellen Regeln). Liefert die Meldung fuer den Anwender.
Public Function Neuzuordnen() As String
    Dim data As Variant, n As Long, ci As Object, st As Object, i As Long, vid As String
    Dim stdAll As Double, stdZu As Double, offen As Long, tb As clsTable, agg As Object, nr As Long, ds As String

    modConfig.Reload    ' Aenderungen in S_Config (z. B. ZUORD_R4_AKTIV) ohne Neustart wirksam
    If Not modSperre.Setzen(modText.T("SP_V_NEUZUORDNUNG")) Then
        Neuzuordnen = ""        ' Setzen hat die Meldung schon gezeigt
        Exit Function
    End If
    On Error GoTo EH
    modApp.BeginBulk modText.T("CATS_NEUZUORDNUNG")
    Set tb = New clsTable
    tb.Init T_CATS
    tb.Load
    Set ci = modCatsZuord.ColumnIndex(tb)
    n = tb.LiveCount
    data = tb.ToArray(1)
    Set st = modCatsZuord.LoadState()
    If n > 0 Then
        modCatsZuord.Assign data, n, ci, st, modConfig.GetBool("ZUORD_R4_AKTIV", False), _
                            modConfig.GetBool("ZUORD_R5_AUTO", False)
    End If
    Set agg = modCatsZuord.Aggregate(data, n, ci, st)
    If n > 0 Then
        tb.ReplaceData data, n
        tb.Flush
    End If
    Set tb = Nothing
    modCatsZuord.WriteMonat agg
    modListen.RefreshKlaerung
    modCalc.Recalculate
    modApp.EndBulk
    modSperre.Loesen
    On Error GoTo 0
    For i = 1 To n
        vid = CStr(data(i, ci(COL_VERTRAG_ID)))
        If vid <> modCatsZuord.V_IGNORIEREN Then
            stdAll = stdAll + CDbl(data(i, ci(COL_STUNDEN)))
            If modCatsZuord.IsAssigned(vid, st) Then
                stdZu = stdZu + CDbl(data(i, ci(COL_STUNDEN)))
            Else
                offen = offen + 1
            End If
        End If
    Next i
    modLog.LogInfo "modImportCATS", "Neuzuordnen", n & " Buchungen, " & offen & " offen"
    If stdAll <> 0 Then
        Neuzuordnen = modText.T("CATS_NEU_ZUGEORDNET", CStr(n), Format$(stdZu / stdAll, "0.0%"), CStr(offen))
    Else
        Neuzuordnen = modText.T("CATS_NEU_ZUGEORDNET", CStr(n), "-", CStr(offen))
    End If
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modApp.EndBulk True
    modSperre.Loesen
    Err.Raise nr, "modImportCATS.Neuzuordnen", ds
End Function
