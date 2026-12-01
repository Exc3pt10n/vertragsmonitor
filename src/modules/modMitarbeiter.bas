Attribute VB_Name = "modMitarbeiter"
'==============================================================================
' modMitarbeiter - Fachlogik Mitarbeiter (docs Kap. 9.1, tbl_Mitarbeiter)
'
' - Technischer Schluessel MA_ID aus dem Nummernkreis MITARBEITER (MA000001)
' - Personalnummer Pflicht, wenn CATS-relevant; eindeutig (Vergleich ohne fuehrende Nullen)
' - Lieferant nur bei externen Mitarbeitern
' - Namensgleichheit ist kein Fehler, sondern eine Rueckfrage (SameNameInfo)
'==============================================================================
Option Explicit

Public Const ART_LISTE As String = "INTERN,EXTERN"
Public Const STATUS_LISTE As String = "AKTIV,INAKTIV,AUSGESCHIEDEN"

Public Function LoadMitarbeiter(ByVal maId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    tb.BuildIndex COL_MA_ID
    r = tb.FindRow(maId)
    If r > 0 Then Set LoadMitarbeiter = modMaint.RecordFromRow(tb, r)
End Function

Public Function DisplayName(ByVal nachname As Variant, ByVal vorname As Variant) As String
    DisplayName = Trim$(CStr(nachname))
    If Len(Trim$(CStr(vorname))) > 0 Then DisplayName = DisplayName & ", " & Trim$(CStr(vorname))
End Function

Public Function IsActiveRecord(ByVal aktiv As Variant, ByVal status As Variant) As Boolean
    IsActiveRecord = Not (VarType(aktiv) = vbBoolean And aktiv = False) And (UCase$(CStr(status)) = "AKTIV" Or Len(CStr(status)) = 0)
End Function

' Auswahlliste: 2D-Array (0-basiert) ID, Name, Personalnr., Art, Status; Empty wenn leer.
Public Function ListMitarbeiter(Optional ByVal includeInactive As Boolean = False) As Variant
    Dim tb As clsTable, r As Long, n As Long, a() As Variant, keep() As Boolean
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    If tb.RowCount = 0 Then Exit Function
    ReDim keep(1 To tb.RowCount)
    For r = 1 To tb.RowCount
        keep(r) = includeInactive Or IsActiveRecord(tb.Value(r, COL_AKTIV), tb.Value(r, COL_STATUS))
        If keep(r) Then n = n + 1
    Next r
    If n = 0 Then Exit Function
    ReDim a(0 To n - 1, 0 To 4)
    n = 0
    For r = 1 To tb.RowCount
        If keep(r) Then
            a(n, 0) = CStr(tb.Value(r, COL_MA_ID))
            a(n, 1) = DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME))
            a(n, 2) = CStr(tb.Value(r, COL_PERNR))
            a(n, 3) = CStr(tb.Value(r, COL_MA_ART))
            a(n, 4) = CStr(tb.Value(r, COL_STATUS))
            n = n + 1
        End If
    Next r
    ListMitarbeiter = a
End Function

' Lieferanten fuer Auswahlfelder: 2D-Array (0-basiert) ID, Name; Empty wenn leer.
Public Function ListLieferanten() As Variant
    Dim tb As clsTable, r As Long, a() As Variant
    Set tb = New clsTable
    tb.Init T_LIEFERANT
    tb.Load
    If tb.RowCount = 0 Then Exit Function
    ReDim a(0 To tb.RowCount - 1, 0 To 1)
    For r = 1 To tb.RowCount
        a(r - 1, 0) = CStr(tb.Value(r, COL_LIEFERANT_ID))
        a(r - 1, 1) = CStr(tb.Value(r, COL_NAME))
    Next r
    ListLieferanten = a
End Function

' Fachliche Pruefung. Liefert Meldungen (leer = in Ordnung).
Public Function Validate(ByVal rec As Object, ByVal isNew As Boolean) As Collection
    Dim errs As Collection, tb As clsTable, r As Long, pernr As String, self As String, t As Variant

    Set errs = New Collection
    If modMaint.IsBlankValue(rec(COL_NACHNAME)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_NACHNAME"))
    If modMaint.IsBlankValue(rec(COL_VORNAME)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_VORNAME"))
    If Not InList(rec(COL_MA_ART), ART_LISTE) Then errs.Add modText.T("VAL_LISTE", modText.T("LBL_MA_ART"), CStr(rec(COL_MA_ART)))
    If Not InList(rec(COL_STATUS), STATUS_LISTE) Then errs.Add modText.T("VAL_LISTE", modText.T("LBL_STATUS"), CStr(rec(COL_STATUS)))

    If rec.Exists(COL_PERNR) Then
        pernr = modParse.NormKey(rec(COL_PERNR))
    ElseIf Not isNew Then
        pernr = StoredPernr(CStr(rec(COL_MA_ID)))
    End If
    If rec(COL_CATS_RELEVANT) = True And Len(pernr) = 0 Then errs.Add modText.T("VAL_PERNR_CATS")
    If Len(pernr) > 0 Then
        If Not isNew Then self = CStr(rec(COL_MA_ID))
        Set tb = New clsTable
        tb.Init T_MITARBEITER
        tb.Load
        For r = 1 To tb.RowCount
            If modParse.NormKey(tb.Value(r, COL_PERNR)) = pernr And CStr(tb.Value(r, COL_MA_ID)) <> self Then
                errs.Add modText.T("VAL_PERNR_DOPPELT", pernr, _
                                   DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME)) & " (" & tb.Value(r, COL_MA_ID) & ")")
                Exit For
            End If
        Next r
    End If

    If VarType(rec(COL_EINTRITT)) = vbDate And VarType(rec(COL_AUSTRITT)) = vbDate Then
        If rec(COL_AUSTRITT) < rec(COL_EINTRITT) Then errs.Add modText.T("VAL_AUSTRITT_VOR_EINTRITT")
    End If
    If CStr(rec(COL_STATUS)) = "AUSGESCHIEDEN" And VarType(rec(COL_AUSTRITT)) <> vbDate Then
        errs.Add modText.T("VAL_AUSGESCHIEDEN_OHNE_AUSTRITT")
    End If
    If CStr(rec(COL_MA_ART)) = "INTERN" And Not modMaint.IsBlankValue(rec(COL_LIEFERANT_ID)) Then
        errs.Add modText.T("VAL_LIEFERANT_INTERN")
    End If

    For Each t In modMaint.ValidateTypes(T_MITARBEITER, rec)
        errs.Add t
    Next t
    Set Validate = errs
End Function

Private Function StoredPernr(ByVal maId As String) As String
    Dim rec As Object
    Set rec = LoadMitarbeiter(maId)
    If Not rec Is Nothing Then StoredPernr = modParse.NormKey(rec(COL_PERNR))
End Function

' Eingabe im Lieferantenfeld -> Lieferanten-ID: vorhandene ID, sonst Name eines vorhandenen
' Lieferanten, sonst die Eingabe selbst (wird beim Speichern als neuer Lieferant angelegt).
Public Function ResolveLieferant(ByVal eingabe As String) As String
    Dim tb As clsTable, r As Long
    eingabe = Trim$(eingabe)
    ResolveLieferant = eingabe
    If Len(eingabe) = 0 Then Exit Function
    Set tb = New clsTable
    tb.Init T_LIEFERANT
    tb.Load
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.Value(r, COL_LIEFERANT_ID)), eingabe, vbTextCompare) = 0 Then
            ResolveLieferant = CStr(tb.Value(r, COL_LIEFERANT_ID))
            Exit Function
        End If
    Next r
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.Value(r, COL_NAME)), eingabe, vbTextCompare) = 0 Then
            ResolveLieferant = CStr(tb.Value(r, COL_LIEFERANT_ID))
            Exit Function
        End If
    Next r
End Function

' Legt einen unbekannten Lieferanten an (Name = ID, bis der SAP-Import den Namen liefert).
Private Sub EnsureLieferant(ByVal lieferantId As String)
    Dim tb As clsTable, rec As Object
    If Len(lieferantId) = 0 Then Exit Sub
    Set tb = New clsTable
    tb.Init T_LIEFERANT
    tb.Load
    tb.BuildIndex COL_LIEFERANT_ID
    If tb.FindRow(lieferantId) > 0 Then Exit Sub
    Set rec = modMaint.NewRecord()
    rec(COL_LIEFERANT_ID) = lieferantId
    rec(COL_NAME) = lieferantId
    rec(COL_AKTIV) = True
    modMaint.SaveRecord tb, T_LIEFERANT, Array(COL_LIEFERANT_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
End Sub

' Andere Mitarbeiter mit gleichem Namen als Text (leer = keine).
Public Function SameNameInfo(ByVal rec As Object) As String
    Dim tb As clsTable, r As Long, s As String, self As String
    self = CStr(rec(COL_MA_ID))
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    For r = 1 To tb.RowCount
        If StrComp(Trim$(CStr(tb.Value(r, COL_NACHNAME))), Trim$(CStr(rec(COL_NACHNAME))), vbTextCompare) = 0 And _
           StrComp(Trim$(CStr(tb.Value(r, COL_VORNAME))), Trim$(CStr(rec(COL_VORNAME))), vbTextCompare) = 0 And _
           CStr(tb.Value(r, COL_MA_ID)) <> self Then
            s = s & "- " & tb.Value(r, COL_MA_ID) & " " & DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME)) & _
                IIf(Len(CStr(tb.Value(r, COL_PERNR))) > 0, " (" & tb.Value(r, COL_PERNR) & ")", "") & vbLf
        End If
    Next r
    SameNameInfo = s
End Function

' Speichert; liefert Validierungsmeldungen (leer = gespeichert). Bei Neuanlage wird MA_ID in rec gesetzt.
Public Function Save(ByVal rec As Object, ByVal isNew As Boolean) As Collection
    Dim errs As Collection, tb As clsTable
    Set errs = Validate(rec, isNew)
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If

    modApp.BeginBulk
    modMaint.BeginChanges
    If isNew Then
        rec(COL_MA_ID) = modIds.NextId("MITARBEITER")
        rec(COL_AKTIV) = True
    End If
    If CStr(rec(COL_MA_ART)) = "EXTERN" Then EnsureLieferant CStr(rec(COL_LIEFERANT_ID))
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    tb.BuildIndex COL_MA_ID
    modMaint.SaveRecord tb, T_MITARBEITER, Array(COL_MA_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modMitarbeiter", "Save", "Mitarbeiter gespeichert: " & rec(COL_MA_ID)
    Set Save = errs
End Function

Private Function InList(ByVal v As Variant, ByVal liste As String) As Boolean
    InList = (InStr(1, "," & liste & ",", "," & CStr(v) & ",", vbBinaryCompare) > 0 And Len(CStr(v)) > 0)
End Function
