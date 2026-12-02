Attribute VB_Name = "frmKlaerung"
'==============================================================================
' frmKlaerung - Klaerung einer Gruppe offener CATS-Buchungen (Layout: schema/forms/frmKlaerung.csv)
' Fachlogik: modKlaerung (Regel pruefen/speichern), modImportCATS.Neuzuordnen
'
'   Set f = New frmKlaerung: f.OpenFor gruppe, readOnly: msg = f.ResultText: Unload f
'   gruppe = Array aus modKlaerung.BuildGroups / FindGroup, oder modKlaerung.RegelGruppe (Pflege einer Regel)
'==============================================================================
Option Explicit

Private mGroup As Variant
Private mReadOnly As Boolean
Private mResult As String
Private mState As Object
Private mLoading As Boolean
Private mEditId As String            ' bearbeitete Regel ("" = neue Regel)
Private mEditKont As String          ' Kontierung der bearbeiteten Regel

' Meldung fuer den Aufrufer nach einer Aktion ("" = nichts geaendert)
Public Property Get ResultText() As String
    ResultText = mResult
End Property

Public Sub OpenFor(ByVal gruppe As Variant, Optional ByVal readOnly As Boolean = False)
    Dim von As Date, per As Long
    mGroup = gruppe
    mReadOnly = readOnly
    mLoading = True
    Set mState = modCatsZuord.LoadState()

    If IstRegelPflege() Then
        Me.Caption = modText.T("KL_TITEL_REGEL")
        lblGruppe.Caption = modText.T("KL_GRUPPE_REGEL", CStr(G(modKlaerung.G_PERNR)), NameText())
    Else
        lblGruppe.Caption = modText.T("KL_GRUPPE", CStr(G(modKlaerung.G_PERNR)), NameText(), CStr(G(modKlaerung.G_KONT)), _
            IIf(Len(CStr(G(modKlaerung.G_PROJ))) > 0, CStr(G(modKlaerung.G_PROJ)), "-"), _
            modImportCATS.PeriodText(CLng(G(modKlaerung.G_PERIODE))), CStr(G(modKlaerung.G_ANZ)), _
            modUI.FormatUserNumber(G(modKlaerung.G_STD)), modUI.FormatUserDate(G(modKlaerung.G_VON)), _
            modUI.FormatUserDate(G(modKlaerung.G_BIS)), modKlaerung.GrundText(CStr(G(modKlaerung.G_GRUND))))
    End If
    chkNurKontierung.Caption = modText.T("KL_NUR_KONTIERUNG", CStr(G(modKlaerung.G_KONT)))
    chkNurKontierung.Value = (Len(CStr(G(modKlaerung.G_KONT))) > 0)
    chkNurKontierung.Enabled = (Len(CStr(G(modKlaerung.G_KONT))) > 0)

    ' Vorschlag: ganzer Monat der Gruppe
    per = CLng(G(modKlaerung.G_PERIODE))
    von = DateSerial(per \ 100, per Mod 100, 1)
    txtAb.Value = modUI.FormatUserDate(von)
    txtBis.Value = modUI.FormatUserDate(DateSerial(per \ 100, per Mod 100 + 1, 0))

    FillVertraege
    optVertrag.Value = True
    cmdMitarbeiter.Enabled = (Len(CStr(G(modKlaerung.G_MA))) = 0) And Not mReadOnly
    FillRegeln
    lblInfo.Caption = ""
    If IstRegelPflege() Then LadeRegel Mid$(CStr(G(modKlaerung.G_KEY)), Len("REGEL|") + 1)
    If mReadOnly Then
        cmdRegel.Enabled = False
        cmdRegelLoeschen.Enabled = False
        cmdRegelNeu.Enabled = False
        lblInfo.Caption = modText.T("INFO_NUR_LESEN")
    End If
    mLoading = False
    Me.Show
End Sub

Private Function G(ByVal idx As Long) As Variant
    G = mGroup(idx)
End Function

Private Function IstRegelPflege() As Boolean
    IstRegelPflege = (CStr(G(modKlaerung.G_GRUND)) = modKlaerung.GRUND_REGEL)
End Function

' Vorhandene Regel in die Felder laden; Speichern aendert dann diese Regel
Private Sub LadeRegel(ByVal id As String)
    Dim o As Object, i As Long
    Set o = modKlaerung.LoadOverride(id)
    If o Is Nothing Then Exit Sub
    mEditId = id
    mEditKont = Trim$(CStr(o.Item(COL_KONTIERUNG)))
    txtAb.Value = modUI.FormatUserDate(o.Item(COL_GUELTIG_AB))
    txtBis.Value = modUI.FormatUserDate(o.Item(COL_GUELTIG_BIS))
    txtBegruendung.Value = CStr(o.Item(COL_BEGRUENDUNG))
    If Len(mEditKont) > 0 Then
        chkNurKontierung.Caption = modText.T("KL_NUR_KONTIERUNG", mEditKont)
        chkNurKontierung.Enabled = True
        chkNurKontierung.Value = True
    Else
        chkNurKontierung.Value = False
    End If
    If CStr(o.Item(COL_VERTRAG_ID)) = modCatsZuord.V_IGNORIEREN Then
        optIgnorieren.Value = True
    Else
        optVertrag.Value = True
        For i = 0 To cboVertrag.ListCount - 1
            If CStr(cboVertrag.List(i, 0)) = CStr(o.Item(COL_VERTRAG_ID)) Then
                cboVertrag.ListIndex = i
                Exit For
            End If
        Next i
    End If
    For i = 0 To lstRegeln.ListCount - 1
        If CStr(lstRegeln.List(i, 0)) = id Then lstRegeln.ListIndex = i
    Next i
    lblInfo.Caption = modText.T("KL_INFO_AENDERN", id)
End Sub

Private Sub lstRegeln_Click()
    If mLoading Or mReadOnly Then Exit Sub
    If lstRegeln.ListIndex < 0 Then Exit Sub
    mLoading = True
    LadeRegel CStr(lstRegeln.List(lstRegeln.ListIndex, 0))
    mLoading = False
End Sub

Private Sub cmdRegelNeu_Click()
    Dim per As Long
    mEditId = ""
    mEditKont = ""
    mLoading = True
    lstRegeln.ListIndex = -1
    mLoading = False
    per = CLng(G(modKlaerung.G_PERIODE))
    txtAb.Value = modUI.FormatUserDate(DateSerial(per \ 100, per Mod 100, 1))
    txtBis.Value = modUI.FormatUserDate(DateSerial(per \ 100, per Mod 100 + 1, 0))
    txtBegruendung.Value = ""
    chkNurKontierung.Caption = modText.T("KL_NUR_KONTIERUNG", CStr(G(modKlaerung.G_KONT)))
    chkNurKontierung.Enabled = (Len(CStr(G(modKlaerung.G_KONT))) > 0)
    chkNurKontierung.Value = (Len(CStr(G(modKlaerung.G_KONT))) > 0)
    lblInfo.Caption = modText.T("KL_INFO_NEU")
End Sub

Private Function NameText() As String
    NameText = CStr(G(modKlaerung.G_NAME))
    If Len(CStr(G(modKlaerung.G_MA))) = 0 Then NameText = NameText & " " & modText.T("KL_NAME_UNBEKANNT")
End Function

' Vertraege: zuerst die Vorschlaege (markiert), dann alle uebrigen gueltigen Vertraege nach ID
Private Sub FillVertraege()
    Dim vors As Variant, x As Variant, a() As Variant, n As Long, i As Long, ids As Collection, seen As Object
    Dim vid As Variant, v As Object, others As Collection

    Set ids = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    If Len(CStr(G(modKlaerung.G_VORSCHLAG))) > 0 Then
        vors = Split(CStr(G(modKlaerung.G_VORSCHLAG)), ",")
        For Each x In vors
            If mState("V").Exists(CStr(x)) And Not seen.Exists(CStr(x)) Then
                ids.Add CStr(x)
                seen(CStr(x)) = True
            End If
        Next x
    End If
    n = ids.Count
    Set others = New Collection
    For Each vid In mState("V").Keys
        If Not seen.Exists(CStr(vid)) Then others.Add CStr(vid)
    Next vid
    cboVertrag.Clear
    If ids.Count + others.Count = 0 Then Exit Sub
    ReDim a(0 To ids.Count + others.Count - 1, 0 To 1)
    i = 0
    For Each x In ids
        Set v = mState("V")(CStr(x))
        a(i, 0) = CStr(x)
        a(i, 1) = modText.T("KL_VORSCHLAG") & ": " & VertragText(v)
        i = i + 1
    Next x
    For Each x In SortedList(others)
        Set v = mState("V")(CStr(x))
        a(i, 0) = CStr(x)
        a(i, 1) = VertragText(v)
        i = i + 1
    Next x
    cboVertrag.List = a
    cboVertrag.TextColumn = 2
    If n > 0 Then cboVertrag.ListIndex = 0
End Sub

Private Function VertragText(ByVal v As Object) As String
    Dim s As String
    s = CStr(v.Item(COL_BEZEICHNUNG))
    If Len(CStr(v.Item(COL_KONTIERUNG))) > 0 Then s = s & " | " & CStr(v.Item(COL_KONTIERUNG))
    If Len(CStr(v.Item(COL_SAP_EBELN))) > 0 Then s = s & " | " & CStr(v.Item(COL_SAP_EBELN)) & "/" & CStr(v.Item(COL_SAP_EBELP))
    s = s & " | " & modUI.FormatUserDate(v.Item(COL_START)) & " - " & modUI.FormatUserDate(v.Item(COL_ENDE))
    VertragText = s
End Function

Private Function SortedList(ByVal c As Collection) As Collection
    Dim res As Collection, x As Variant, i As Long, placed As Boolean
    Set res = New Collection
    For Each x In c
        placed = False
        For i = 1 To res.Count
            If StrComp(CStr(x), CStr(res(i)), vbBinaryCompare) < 0 Then
                res.Add CStr(x), Before:=i
                placed = True
                Exit For
            End If
        Next i
        If Not placed Then res.Add CStr(x)
    Next x
    Set SortedList = res
End Function

Private Sub FillRegeln()
    Dim a As Variant
    lstRegeln.Clear
    a = modKlaerung.ListOverrides(CStr(G(modKlaerung.G_PERNR)))
    If Not IsEmpty(a) Then lstRegeln.List = a
    cmdRegelLoeschen.Enabled = Not mReadOnly And lstRegeln.ListCount > 0
End Sub

Private Sub optVertrag_Click()
    cboVertrag.Enabled = True
End Sub

Private Sub optIgnorieren_Click()
    cboVertrag.Enabled = False
End Sub

'------------------------------------------------------------------------------
' Aktionen
'------------------------------------------------------------------------------

Private Sub cmdRegel_Click()
    Dim abV As Variant, bisV As Variant, ziel As String, kont As String, ok As Boolean
    Dim rec As Object, errs As Collection, x As Variant, msg As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    abV = modUI.ParseUserDate(CStr(txtAb.Value), ok)
    If Not ok Then abV = Empty
    bisV = modUI.ParseUserDate(CStr(txtBis.Value), ok)
    If Not ok Then bisV = Empty
    If optIgnorieren.Value Then
        ziel = modCatsZuord.V_IGNORIEREN
    ElseIf cboVertrag.ListIndex >= 0 Then
        ziel = CStr(cboVertrag.List(cboVertrag.ListIndex, 0))
    End If
    If chkNurKontierung.Value Then
        If Len(mEditId) > 0 And Len(mEditKont) > 0 Then kont = mEditKont Else kont = CStr(G(modKlaerung.G_KONT))
    End If
    Set rec = modKlaerung.NewOverride(CStr(G(modKlaerung.G_PERNR)), kont, abV, bisV, ziel, CStr(txtBegruendung.Value))
    If Len(mEditId) > 0 Then rec.Item(COL_OVERRIDE_ID) = mEditId     ' vorhandene Regel aendern
    Set errs = modKlaerung.SaveOverride(rec, mState)
    If errs.Count > 0 Then
        For Each x In errs
            msg = msg & IIf(Len(msg) > 0, vbLf, "") & CStr(x)
        Next x
        MsgBox msg, vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    ' Regel ist gespeichert: Formular schliessen, Neuzuordnung getrennt (Fehler dort -> Hinweis)
    Me.Hide
    If Len(mEditId) > 0 Then
        mResult = modText.T("KL_GEAENDERT", CStr(rec.Item(COL_OVERRIDE_ID)), RunNeuzuordnen())
    Else
        mResult = modText.T("KL_GESPEICHERT", CStr(rec.Item(COL_OVERRIDE_ID)), RunNeuzuordnen())
    End If
    Exit Sub
EH:
    modErr.Handle "frmKlaerung", "cmdRegel_Click"
End Sub

Private Sub cmdMitarbeiter_Click()
    Dim f As frmMitarbeiter, saved As Boolean
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    Set f = New frmMitarbeiter
    f.OpenFor "", False, CStr(G(modKlaerung.G_PERNR)), CStr(G(modKlaerung.G_NAME))
    saved = f.Saved
    Unload f
    If Not saved Then Exit Sub
    modListen.RefreshMitarbeiter
    Me.Hide
    mResult = modText.T("KL_MA_ANGELEGT", RunNeuzuordnen())
    Exit Sub
EH:
    modErr.Handle "frmKlaerung", "cmdMitarbeiter_Click"
End Sub

Private Sub cmdRegelLoeschen_Click()
    Dim id As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    If lstRegeln.ListIndex < 0 Then
        MsgBox modText.T("KL_KEINE_REGEL_GEWAEHLT"), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = CStr(lstRegeln.List(lstRegeln.ListIndex, 0))
    If MsgBox(modText.T("KL_LOESCHEN_FRAGE", id), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    modKlaerung.DeleteOverride id
    Me.Hide
    mResult = modText.T("KL_GELOESCHT", id, RunNeuzuordnen())
    Exit Sub
EH:
    modErr.Handle "frmKlaerung", "cmdRegelLoeschen_Click"
End Sub

' Neuzuordnung nach einer gespeicherten Aenderung; ein Fehler bricht die gespeicherte Aenderung nicht ab
Private Function RunNeuzuordnen() As String
    On Error GoTo EH
    RunNeuzuordnen = modImportCATS.Neuzuordnen()
    Exit Function
EH:
    modErr.Handle "frmKlaerung", "RunNeuzuordnen", False
    RunNeuzuordnen = modText.T("KL_NEUZUORDNUNG_FEHLER")
End Function

Private Sub cmdClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
