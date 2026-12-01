Attribute VB_Name = "modVerlaengerung"
'==============================================================================
' modVerlaengerung - Folgevertrag anlegen oder verknuepfen (docs Kap. 10.3 frmVerlaengerung)
'
' In SAP ist eine Verlaengerung meist eine neue Bestellung. Zwei Wege:
'   Verknuepfen    vorhandener (importierter) Vertrag wird Folgevertrag: VORGAENGER_ID = alter Vertrag
'   Neu anlegen    Entwurf mit Beginn = Ende + 1, Stammdaten des Vorgaengers, neuem Ende/Budget/Tagessatz und
'                  (optional) den laufenden Zuordnungen; VORGAENGER_ID = alter Vertrag
' Laufzeit-/Budgetaenderungen am selben Vertrag pflegt der Vertragsassistent (bzw. bei SAP-Vertraegen der Import).
' Beide Wege protokollieren am alten Vertrag einen Eintrag in tbl_Vertragsaenderung (Art FOLGEVERTRAG).
' Die Kette der Vorgaenger zaehlt fuer die Einsatzdauer (Ampelindikator EINSATZDAUER).
'==============================================================================
Option Explicit

Public Const ART_FOLGEVERTRAG As String = "FOLGEVERTRAG"

'------------------------------------------------------------------------------
' Pruefungen (ohne Tabellenzugriff)
'------------------------------------------------------------------------------

Public Function ValidateNeu(ByVal alt As Object, ByVal ende As Variant, ByVal budgetPt As Variant, _
                            ByVal budgetEur As Variant, ByVal satz As Variant, ByVal grund As String) As Collection
    Dim errs As Collection
    Set errs = New Collection
    If VarType(alt(COL_ENDE)) <> vbDate Then
        errs.Add modText.T("VL_ERR_KEIN_ENDE")
    ElseIf VarType(ende) <> vbDate Then
        errs.Add modText.T("VAL_DATUM", modText.T("LBL_ENDE"))
    ElseIf ende <= alt(COL_ENDE) Then
        errs.Add modText.T("VL_ERR_ENDE", modUI.FormatUserDate(alt(COL_ENDE)))
    End If
    If Not modMaint.IsNumberValue(budgetPt) Then
        errs.Add modText.T("VAL_ZAHL", modText.T("LBL_BUDGET_PT"))
    ElseIf budgetPt <= 0 Then
        errs.Add modText.T("VAL_ZAHL", modText.T("LBL_BUDGET_PT"))
    End If
    If Not modMaint.IsBlankValue(budgetEur) Then
        If Not modMaint.IsNumberValue(budgetEur) Then
            errs.Add modText.T("VAL_ZAHL", modText.T("LBL_BUDGET_EUR"))
        ElseIf budgetEur < 0 Then
            errs.Add modText.T("VAL_NICHT_NEGATIV", modText.T("LBL_BUDGET_EUR"))
        End If
    End If
    If Not modMaint.IsNumberValue(satz) Then
        errs.Add modText.T("VAL_ZAHL", modText.T("LBL_TAGESSATZ"))
    ElseIf satz <= 0 Then
        errs.Add modText.T("VAL_ZAHL", modText.T("LBL_TAGESSATZ"))
    End If
    If Len(Trim$(grund)) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("VL_GRUND"))
    Set ValidateNeu = errs
End Function

' vorgaenger: VERTRAG_ID -> VORGAENGER_ID. True, wenn neu bereits Vorgaenger (direkt/indirekt) von alt ist.
Public Function WaereZyklus(ByVal vorgaenger As Object, ByVal altId As String, ByVal neuId As String) As Boolean
    Dim cur As String, n As Long
    If altId = neuId Then
        WaereZyklus = True
        Exit Function
    End If
    cur = altId
    Do While vorgaenger.Exists(cur) And n < 1000
        cur = CStr(vorgaenger(cur))
        If Len(cur) = 0 Then Exit Do
        If cur = neuId Then
            WaereZyklus = True
            Exit Function
        End If
        n = n + 1
    Loop
End Function

'------------------------------------------------------------------------------
' Vorschlaege und Auswahl
'------------------------------------------------------------------------------

' Vorschlag fuer den neuen Vertrag: Array(Ende, Budget PT, Budget EUR, Tagessatz)
Public Function Vorschlag(ByVal alt As Object) As Variant
    Dim e As Variant, satz As Variant, k As Variant
    If VarType(alt(COL_ENDE)) = vbDate Then e = DateSerial(Year(alt(COL_ENDE)) + 1, Month(alt(COL_ENDE)), Day(alt(COL_ENDE)))
    For Each k In modVertrag.LoadKonditionen(CStr(alt(COL_VERTRAG_ID)))
        If modMaint.IsNumberValue(k(3)) Then satz = k(3)     ' letzter (nach Beginn sortiert)
    Next k
    Vorschlag = Array(e, alt(COL_BUDGET_PT), alt(COL_BUDGET_EUR), satz)
End Function

' Vertraege, die als Folgevertrag in Frage kommen (2D, 0-basiert): ID, Bezeichnung, Beginn, Ende, Lieferant,
' Kontierung - beginnen nach dem alten Vertrag, haben noch keinen Vorgaenger, gleicher Lieferant oder Kontierung
Public Function Kandidaten(ByVal alt As Object) As Variant
    Dim tb As clsTable, r As Long, c As Collection, a() As Variant, i As Long, x As Variant
    Dim lief As String, kont As String, s0 As Variant
    Set c = New Collection
    lief = CStr(alt(COL_LIEFERANT_ID))
    kont = CStr(alt(COL_KONTIERUNG))
    s0 = alt(COL_START)
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) <> CStr(alt(COL_VERTRAG_ID)) And _
           Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) And _
           Len(CStr(tb.Value(r, COL_VORGAENGER_ID))) = 0 And VarType(tb.Value(r, COL_START)) = vbDate Then
            If (Len(lief) > 0 And CStr(tb.Value(r, COL_LIEFERANT_ID)) = lief) Or _
               (Len(kont) > 0 And CStr(tb.Value(r, COL_KONTIERUNG)) = kont) Then
                If VarType(s0) <> vbDate Then
                    c.Add r
                ElseIf tb.Value(r, COL_START) > s0 Then
                    c.Add r
                End If
            End If
        End If
    Next r
    If c.Count = 0 Then Exit Function
    ReDim a(0 To c.Count - 1, 0 To 5)
    For Each x In c
        a(i, 0) = CStr(tb.Value(x, COL_VERTRAG_ID))
        a(i, 1) = CStr(tb.Value(x, COL_BEZEICHNUNG))
        a(i, 2) = modUI.FormatUserDate(tb.Value(x, COL_START))
        a(i, 3) = modUI.FormatUserDate(tb.Value(x, COL_ENDE))
        a(i, 4) = CStr(tb.Value(x, COL_LIEFERANT_ID))
        a(i, 5) = CStr(tb.Value(x, COL_KONTIERUNG))
        i = i + 1
    Next x
    Kandidaten = a
End Function

' Vorhandener Folgevertrag (Vertrag mit VORGAENGER_ID = alter Vertrag), "" = keiner
Public Function Nachfolger(ByVal altId As String) As String
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VORGAENGER_ID)) = altId Then
            Nachfolger = CStr(tb.Value(r, COL_VERTRAG_ID))
            Exit Function
        End If
    Next r
End Function

'------------------------------------------------------------------------------
' Ausfuehren
'------------------------------------------------------------------------------

' Vorhandenen Vertrag als Folgevertrag verknuepfen
Public Function Verknuepfen(ByVal altId As String, ByVal neuId As String, ByVal grund As String) As Collection
    Dim errs As Collection, tb As clsTable, r As Long, vorg As Object, rec As Object, nr As Long, ds As String
    Set errs = New Collection
    If Len(Trim$(grund)) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("VL_GRUND"))
    If Len(neuId) = 0 Then errs.Add modText.T("VL_ERR_KEIN_KANDIDAT")
    If errs.Count > 0 Then
        Set Verknuepfen = errs
        Exit Function
    End If
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    tb.BuildIndex COL_VERTRAG_ID
    Set vorg = CreateObject("Scripting.Dictionary")
    For r = 1 To tb.RowCount
        vorg(CStr(tb.Value(r, COL_VERTRAG_ID))) = CStr(tb.Value(r, COL_VORGAENGER_ID))
    Next r
    If tb.FindRow(neuId) = 0 Then
        errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), neuId)
    ElseIf WaereZyklus(vorg, altId, neuId) Then
        errs.Add modText.T("VL_ERR_ZYKLUS", neuId)
    ElseIf Len(CStr(vorg(neuId))) > 0 And CStr(vorg(neuId)) <> altId Then
        errs.Add modText.T("VL_ERR_HAT_VORGAENGER", neuId, CStr(vorg(neuId)))
    ElseIf Len(Nachfolger(altId)) > 0 And Nachfolger(altId) <> neuId Then
        errs.Add modText.T("VL_ERR_HAT_NACHFOLGER", altId, Nachfolger(altId))
    End If
    If errs.Count > 0 Then
        Set Verknuepfen = errs
        Exit Function
    End If
    On Error GoTo EH
    modApp.BeginBulk
    modMaint.BeginChanges
    Set rec = modMaint.NewRecord()
    rec(COL_VERTRAG_ID) = neuId
    rec(COL_VORGAENGER_ID) = altId
    modMaint.SaveRecord tb, T_VERTRAG, Array(COL_VERTRAG_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    Protokoll altId, "", neuId, grund
    modMaint.CommitChanges
    modApp.EndBulk
    Set Verknuepfen = errs
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modMaint.DiscardChanges
    modApp.EndBulk
    Err.Raise nr, "modVerlaengerung.Verknuepfen", ds
End Function

' Neuen Folgevertrag (Entwurf) anlegen; neuId erhaelt die ID
Public Function NeuAnlegen(ByVal altId As String, ByVal ende As Variant, ByVal budgetPt As Variant, ByVal budgetEur As Variant, _
                           ByVal satz As Variant, ByVal grund As String, ByVal mitZuordnungen As Boolean, _
                           ByRef neuId As String) As Collection
    Dim errs As Collection, alt As Object, rec As Object, tbV As clsTable, tbK As clsTable, tbZ As clsTable
    Dim r As Long, f As Variant, start As Date, z As Object, nr As Long, ds As String, std As Double
    Set alt = modVertrag.LoadVertrag(altId)
    If alt Is Nothing Then
        Set errs = New Collection
        errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), altId)
        Set NeuAnlegen = errs
        Exit Function
    End If
    If modMaint.IsNumberValue(budgetPt) And modMaint.IsBlankValue(budgetEur) And modMaint.IsNumberValue(satz) Then
        budgetEur = CDbl(budgetPt) * CDbl(satz)
    End If
    Set errs = ValidateNeu(alt, ende, budgetPt, budgetEur, satz, grund)
    If Len(Nachfolger(altId)) > 0 Then errs.Add modText.T("VL_ERR_HAT_NACHFOLGER", altId, Nachfolger(altId))
    If errs.Count > 0 Then
        Set NeuAnlegen = errs
        Exit Function
    End If
    start = alt(COL_ENDE) + 1
    On Error GoTo EH
    modApp.BeginBulk
    modMaint.BeginChanges

    Set rec = modMaint.NewRecord()
    neuId = modIds.NextId("VERTRAG")
    rec(COL_VERTRAG_ID) = neuId
    For Each f In Array(COL_BEZEICHNUNG, COL_PROJEKT_ID, COL_PROJEKTLEITER, COL_VERTRAGSVERANTW, COL_LIEFERANT_ID, _
                        COL_VERTRAGSART, COL_KONTIERUNG, COL_ABRECH_EINHEIT, COL_STD_JE_PT, COL_KUEND_FRIST_TAGE, _
                        COL_BESCHAFF_VORLAUF_TAGE, COL_VERTRAGSGRUPPE_ID)
        If Not modMaint.IsBlankValue(alt(f)) Then rec(f) = alt(f)
    Next f
    rec(COL_STATUS) = "ENTWURF"
    rec(COL_VERL_BEDARF) = "UNKLAR"
    rec(COL_VERL_OPTION) = False
    rec(COL_START) = start
    rec(COL_ENDE) = CDate(ende)
    rec(COL_BUDGET_PT) = CDbl(budgetPt)
    rec(COL_BUDGET_EUR) = CDbl(budgetEur)
    rec(COL_VORGAENGER_ID) = altId
    rec(COL_AKTIV) = True
    Set tbV = New clsTable
    tbV.Init T_VERTRAG
    tbV.Load
    tbV.BuildIndex COL_VERTRAG_ID
    modMaint.SaveRecord tbV, T_VERTRAG, Array(COL_VERTRAG_ID), rec, modMaint.QUELLE_FORM
    tbV.Flush

    ' Tagessatz fuer die neue Laufzeit
    Set tbK = New clsTable
    tbK.Init T_KONDITION
    tbK.Load
    tbK.BuildIndex COL_KONDITION_ID
    Set rec = modMaint.NewRecord()
    rec(COL_KONDITION_ID) = modIds.NextId("KONDITION")
    rec(COL_VERTRAG_ID) = neuId
    rec(COL_GUELTIG_AB) = start
    rec(COL_GUELTIG_BIS) = CDate(ende)
    rec(COL_TAGESSATZ) = CDbl(satz)
    If CStr(alt(COL_ABRECH_EINHEIT)) = "STUNDE" Then
        If modMaint.IsNumberValue(alt(COL_STD_JE_PT)) Then std = CDbl(alt(COL_STD_JE_PT))
        If std <= 0 Then std = modConfig.GetNum("STD_JE_PT_DEFAULT", 8)
        rec(COL_STUNDENSATZ) = CDbl(satz) / std
    End If
    modMaint.SaveRecord tbK, T_KONDITION, Array(COL_KONDITION_ID), rec, modMaint.QUELLE_FORM
    tbK.Flush

    ' laufende Zuordnungen uebernehmen (ab Beginn des Folgevertrags, offen)
    If mitZuordnungen Then
        Set tbZ = New clsTable
        tbZ.Init T_ZUORDNUNG
        tbZ.Load
        tbZ.BuildIndex COL_ZUORDNUNG_ID
        For r = tbZ.RowCount To 1 Step -1
            If CStr(tbZ.Value(r, COL_VERTRAG_ID)) = altId And Not tbZ.IsDeleted(r) Then
                If Not (VarType(tbZ.Value(r, COL_AKTIV)) = vbBoolean And tbZ.Value(r, COL_AKTIV) = False) Then
                    If Not (VarType(tbZ.Value(r, COL_GUELTIG_BIS)) = vbDate And tbZ.Value(r, COL_GUELTIG_BIS) < alt(COL_ENDE)) Then
                        Set z = modMaint.NewRecord()
                        z(COL_ZUORDNUNG_ID) = modIds.NextId("ZUORDNUNG")
                        z(COL_VERTRAG_ID) = neuId
                        z(COL_MA_ID) = tbZ.Value(r, COL_MA_ID)
                        z(COL_GUELTIG_AB) = start
                        z(COL_GUELTIG_BIS) = CDate(ende)     ' Pflichtfeld der Zuordnung
                        If modMaint.IsNumberValue(tbZ.Value(r, COL_AUSLASTUNG_PCT)) Then
                            z(COL_AUSLASTUNG_PCT) = tbZ.Value(r, COL_AUSLASTUNG_PCT)
                        End If
                        z(COL_AKTIV) = True
                        modMaint.SaveRecord tbZ, T_ZUORDNUNG, Array(COL_ZUORDNUNG_ID), z, modMaint.QUELLE_FORM
                    End If
                End If
            End If
        Next r
        tbZ.Flush
    End If
    Protokoll altId, "", neuId, grund
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modVerlaengerung", "NeuAnlegen", "Folgevertrag " & neuId & " zu " & altId
    Set NeuAnlegen = errs
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modMaint.DiscardChanges
    modApp.EndBulk
    Err.Raise nr, "modVerlaengerung.NeuAnlegen", ds
End Function

' Eintrag in tbl_Vertragsaenderung am alten Vertrag
Private Sub Protokoll(ByVal altId As String, ByVal wertAlt As String, ByVal wertNeu As String, ByVal grund As String)
    Dim tb As clsTable, rec As Object
    Set tb = New clsTable
    tb.Init T_VERTRAGSAENDERUNG
    tb.Load
    tb.BuildIndex COL_AEND_ID
    Set rec = modMaint.NewRecord()
    rec(COL_AEND_ID) = modIds.NextId("VERTRAGSAENDERUNG")
    rec(COL_VERTRAG_ID) = altId
    rec(COL_DATUM) = Date
    rec(COL_ART) = ART_FOLGEVERTRAG
    rec(COL_WERT_ALT) = wertAlt
    rec(COL_WERT_NEU) = wertNeu
    rec(COL_GRUND) = Trim$(grund)
    rec(COL_QUELLE) = "MANUELL"     ' tbl_Vertragsaenderung: IMPORT oder MANUELL
    modMaint.SaveRecord tb, T_VERTRAGSAENDERUNG, Array(COL_AEND_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
End Sub
