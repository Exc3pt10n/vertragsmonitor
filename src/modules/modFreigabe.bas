Attribute VB_Name = "modFreigabe"
'==============================================================================
' modFreigabe - Automatische Freigabe importierter Vertraege (Phase 8c, docs Kap. 11.5a)
'
' Importierte Vertraege kommen als ENTWURF. Nach jedem FLM-Import, nach dem Speichern eines Projekts
' (neue Kontierungsmuster) und eines Vertrags ergaenzt Ausfuehren je importiertem Entwurf:
'   - Projekt ueber die Kontierungsmuster (tbl_Kontierung, nur aktive Projekte), wenn leer
'   - Vertragsverantwortlichen = Projektverantwortlicher, wenn leer
'   - Status AKTIV, wenn die Pflichtangaben fuer AKTIV vorliegen (Projekt, Verantwortlicher, Beginn <= Ende,
'     Budget PT und EUR, Lieferant bei externen Vertraegen, mindestens ein Tagessatz); ABGELAUFEN statt AKTIV,
'     wenn das Ende vor heute liegt
' Nicht angefasst werden: von Hand angelegte Vertraege (ohne IMPORT_ID), inaktive Vertraege und Vertraege,
' deren Status jemand in der Maske geaendert hat (tbl_Aenderung, Feld STATUS, Quelle FORM).
' Abschaltbar ueber den Parameter FLM_AUTO_FREIGABE. Offene Entwuerfe mit Grund: Liste L_Freigabe.
'==============================================================================
Option Explicit

' Gruende, warum ein Entwurf offen bleibt (Codes; Texte ueber GrundText)
Public Const G_KEIN_PROJEKT As String = "KEIN_PROJEKT"
Public Const G_KEIN_VERANTW As String = "KEIN_VERANTW"
Public Const G_KEINE_LAUFZEIT As String = "KEINE_LAUFZEIT"
Public Const G_KEIN_BUDGET As String = "KEIN_BUDGET"
Public Const G_KEIN_LIEFERANT As String = "KEIN_LIEFERANT"
Public Const G_KEIN_SATZ As String = "KEIN_SATZ"
Public Const G_MANUELL As String = "MANUELL"

' Felder des Ergebnisses von Entscheide (Array, 0-basiert)
Public Const E_STATUS As Long = 0      ' neuer Status ("" = unveraendert)
Public Const E_PROJEKT As Long = 1     ' neues Projekt ("" = unveraendert)
Public Const E_VERANTW As Long = 2     ' neuer Verantwortlicher ("" = unveraendert)
Public Const E_GRUND As Long = 3       ' Grund, falls der Vertrag Entwurf bleibt ("" = freigegeben)

Private mFrei As Long                  ' Anzahl Freigaben des letzten Laufs

'------------------------------------------------------------------------------
' Regel (ohne Tabellenzugriff, testbar)
'------------------------------------------------------------------------------

' v: Vertrag (.Item / Dictionary). musterProjekt: Projekt aus den Kontierungsmustern ("" = kein Treffer oder
' Projekt inaktiv); projVerantw: Verantwortlicher des (ggf. neuen) Projekts; anzSaetze: Anzahl Tagessaetze;
' manuell: Status wurde in der Maske geaendert.
' Rueckgabe Array(Status, Projekt, Verantwortlicher, Grund) oder Empty, wenn der Vertrag kein importierter
' Entwurf ist (dann nichts zu tun und nicht in L_Freigabe).
Public Function Entscheide(ByVal v As Object, ByVal musterProjekt As String, ByVal projVerantw As String, _
                           ByVal anzSaetze As Long, ByVal manuell As Boolean, ByVal heute As Date) As Variant
    Dim neuStatus As String, neuProj As String, neuVer As String, proj As String, ver As String, grund As String
    If UCase$(Trim$(CStr(v.Item(COL_STATUS)))) <> "ENTWURF" Then Exit Function
    If Len(Trim$(CStr(v.Item(COL_IMPORT_ID)))) = 0 Then Exit Function
    If manuell Then
        Entscheide = Array("", "", "", G_MANUELL)
        Exit Function
    End If
    proj = Trim$(CStr(v.Item(COL_PROJEKT_ID)))
    If Len(proj) = 0 And Len(musterProjekt) > 0 Then
        proj = musterProjekt
        neuProj = musterProjekt
    End If
    ver = Trim$(CStr(v.Item(COL_VERTRAGSVERANTW)))
    If Len(ver) = 0 And Len(proj) > 0 And Len(Trim$(projVerantw)) > 0 Then
        ver = Trim$(projVerantw)
        neuVer = ver
    End If
    If Len(proj) = 0 Then
        grund = G_KEIN_PROJEKT
    ElseIf Len(ver) = 0 Then
        grund = G_KEIN_VERANTW
    ElseIf VarType(v.Item(COL_START)) <> vbDate Or VarType(v.Item(COL_ENDE)) <> vbDate Then
        grund = G_KEINE_LAUFZEIT
    ElseIf v.Item(COL_ENDE) < v.Item(COL_START) Then
        grund = G_KEINE_LAUFZEIT
    ElseIf Not modMaint.IsNumberValue(v.Item(COL_BUDGET_PT)) Or Not modMaint.IsNumberValue(v.Item(COL_BUDGET_EUR)) Then
        grund = G_KEIN_BUDGET
    ElseIf v.Item(COL_BUDGET_PT) <= 0 Or v.Item(COL_BUDGET_EUR) <= 0 Then
        grund = G_KEIN_BUDGET
    ElseIf Left$(UCase$(CStr(v.Item(COL_VERTRAGSART))), 6) = "EXTERN" And Len(Trim$(CStr(v.Item(COL_LIEFERANT_ID)))) = 0 Then
        grund = G_KEIN_LIEFERANT
    ElseIf anzSaetze = 0 Then
        grund = G_KEIN_SATZ
    ElseIf v.Item(COL_ENDE) < heute Then
        neuStatus = "ABGELAUFEN"
    Else
        neuStatus = "AKTIV"
    End If
    Entscheide = Array(neuStatus, neuProj, neuVer, grund)
End Function

Public Function GrundText(ByVal code As String, Optional ByVal kontierung As String = "") As String
    Select Case code
        Case G_KEIN_PROJEKT
            If Len(kontierung) > 0 Then
                GrundText = modText.T("FG_KEIN_PROJEKT_KONT", kontierung)
            Else
                GrundText = modText.T("FG_KEIN_PROJEKT")
            End If
        Case G_KEIN_VERANTW: GrundText = modText.T("FG_KEIN_VERANTW")
        Case G_KEINE_LAUFZEIT: GrundText = modText.T("FG_KEINE_LAUFZEIT")
        Case G_KEIN_BUDGET: GrundText = modText.T("FG_KEIN_BUDGET")
        Case G_KEIN_LIEFERANT: GrundText = modText.T("FG_KEIN_LIEFERANT")
        Case G_KEIN_SATZ: GrundText = modText.T("FG_KEIN_SATZ")
        Case G_MANUELL: GrundText = modText.T("FG_MANUELL")
    End Select
End Function

'------------------------------------------------------------------------------
' Ausfuehren (Tabellen)
'------------------------------------------------------------------------------

' Prueft alle Entwuerfe und speichert Freigaben; Rueckgabe: Meldungstext ("" wenn abgeschaltet).
' Fehler werden nach Aufraeumen (Bulk, Aenderungsprotokoll) weitergegeben.
Public Function Ausfuehren() As String
    Dim tb As clsTable, r As Long, v As Object, ctx As Variant, e As Variant, rec As Object
    Dim nFrei As Long, nOffen As Long, inBulk As Boolean, nr As Long, ds As String
    mFrei = 0
    If Not modConfig.GetBool("FLM_AUTO_FREIGABE", True) Then Exit Function
    On Error GoTo EH
    ctx = Kontext()
    modApp.BeginBulk
    inBulk = True
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    tb.BuildIndex COL_VERTRAG_ID
    For r = 1 To tb.RowCount
        If IstKandidat(tb, r) Then
            Set v = modMaint.RecordFromRow(tb, r)
            e = EntscheideMitKontext(v, ctx)
            If Not IsEmpty(e) Then
                If Len(e(E_PROJEKT)) > 0 Or Len(e(E_VERANTW)) > 0 Or Len(e(E_STATUS)) > 0 Then
                    Set rec = modMaint.NewRecord()
                    rec(COL_VERTRAG_ID) = v(COL_VERTRAG_ID)
                    If Len(e(E_PROJEKT)) > 0 Then rec(COL_PROJEKT_ID) = e(E_PROJEKT)
                    If Len(e(E_VERANTW)) > 0 Then rec(COL_VERTRAGSVERANTW) = e(E_VERANTW)
                    If Len(e(E_STATUS)) > 0 Then rec(COL_STATUS) = e(E_STATUS)
                    modMaint.SaveRecord tb, T_VERTRAG, Array(COL_VERTRAG_ID), rec, modMaint.QUELLE_SYSTEM
                End If
                If Len(e(E_STATUS)) > 0 Then nFrei = nFrei + 1
                If Len(e(E_GRUND)) > 0 Then nOffen = nOffen + 1
            End If
        End If
    Next r
    tb.Flush
    modMaint.CommitChanges
    inBulk = False
    modApp.EndBulk
    If nFrei > 0 Then modLog.LogInfo "modFreigabe", "Ausfuehren", nFrei & " Vertraege freigegeben, " & nOffen & " offen"
    mFrei = nFrei
    Ausfuehren = modText.T("FG_ERGEBNIS", CStr(nFrei), CStr(nOffen))
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modMaint.DiscardChanges
    If inBulk Then modApp.EndBulk
    Err.Raise nr, "modFreigabe.Ausfuehren", ds
End Function

' Wie Ausfuehren, aber ein Fehler bricht den Aufrufer nicht ab (z. B. nach einem erfolgreichen Import):
' er wird protokolliert und als Hinweis zurueckgegeben.
Public Function AusfuehrenSicher() As String
    On Error GoTo EH
    AusfuehrenSicher = Ausfuehren()
    Exit Function
EH:
    modErr.Handle "modFreigabe", "AusfuehrenSicher", False
    AusfuehrenSicher = modText.T("FG_FEHLER")
End Function

Public Function LetzteFreigaben() As Long
    LetzteFreigaben = mFrei
End Function

' Offene Entwuerfe fuer L_Freigabe: Collection von Array(Vertrag als Dictionary, Grund-Code)
Public Function OffeneEntwuerfe() As Collection
    Dim tb As clsTable, r As Long, v As Object, ctx As Variant, e As Variant, res As Collection
    Set res = New Collection
    ctx = Kontext()
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    For r = 1 To tb.RowCount
        If IstKandidat(tb, r) Then
            Set v = modMaint.RecordFromRow(tb, r)
            e = EntscheideMitKontext(v, ctx)
            If Not IsEmpty(e) Then
                If Len(e(E_GRUND)) > 0 Then res.Add Array(v, CStr(e(E_GRUND)))
            End If
        End If
    Next r
    Set OffeneEntwuerfe = res
End Function

' Nur importierte Entwuerfe lesen (kein Datensatz-Dictionary fuer alle anderen Vertraege)
Private Function IstKandidat(ByVal tb As clsTable, ByVal r As Long) As Boolean
    If tb.IsDeleted(r) Then Exit Function
    If VarType(tb.Value(r, COL_AKTIV)) = vbBoolean Then
        If tb.Value(r, COL_AKTIV) = False Then Exit Function
    End If
    If UCase$(Trim$(CStr(tb.Value(r, COL_STATUS)))) <> "ENTWURF" Then Exit Function
    IstKandidat = (Len(Trim$(CStr(tb.Value(r, COL_IMPORT_ID)))) > 0)
End Function

' Hilfsdaten einmal je Lauf: Array(Muster, aktive Projekte -> Verantwortlicher, Saetze je Vertrag, manuelle Status)
Private Function Kontext() As Variant
    Kontext = Array(modProjekt.LoadKontierungsmuster(), ProjektVerantwortliche(), SaetzeJeVertrag(), ManuelleStatus())
End Function

Private Function EntscheideMitKontext(ByVal v As Object, ByVal ctx As Variant) As Variant
    Dim projVer As Object, saetze As Object, manuell As Object, mp As String, proj As String, ver As String, vid As String
    Dim n As Long
    Set projVer = ctx(1)
    Set saetze = ctx(2)
    Set manuell = ctx(3)
    vid = CStr(v(COL_VERTRAG_ID))
    proj = Trim$(CStr(v(COL_PROJEKT_ID)))
    If Len(proj) = 0 Then
        mp = modProjekt.FindProjektForKontierung(CStr(v(COL_KONTIERUNG)), ctx(0))
        If Len(mp) > 0 And Not projVer.Exists(mp) Then mp = ""     ' Muster eines inaktiven Projekts
        proj = mp
    End If
    If projVer.Exists(proj) Then ver = CStr(projVer(proj))
    If saetze.Exists(vid) Then n = CLng(saetze(vid))
    EntscheideMitKontext = Entscheide(v, mp, ver, n, manuell.Exists(vid), Date)
End Function

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbTextCompare
End Function

' Aktive Projekte -> Verantwortlicher
Private Function ProjektVerantwortliche() As Object
    Dim tb As clsTable, r As Long, d As Object
    Set d = NewDict()
    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    For r = 1 To tb.RowCount
        If Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) Then
            If Not d.Exists(CStr(tb.Value(r, COL_PROJEKT_ID))) Then
                d.Add CStr(tb.Value(r, COL_PROJEKT_ID)), CStr(tb.Value(r, COL_VERANTWORTLICHER))
            End If
        End If
    Next r
    Set ProjektVerantwortliche = d
End Function

Private Function SaetzeJeVertrag() As Object
    Dim tb As clsTable, r As Long, d As Object, vid As String
    Set d = NewDict()
    Set tb = New clsTable
    tb.Init T_KONDITION
    tb.Load
    For r = 1 To tb.RowCount
        vid = CStr(tb.Value(r, COL_VERTRAG_ID))
        If modMaint.IsNumberValue(tb.Value(r, COL_TAGESSATZ)) Then d(vid) = CLng(d(vid)) + 1
    Next r
    Set SaetzeJeVertrag = d
End Function

' Vertraege, deren Status jemand in der Maske geaendert hat
Private Function ManuelleStatus() As Object
    Dim tb As clsTable, r As Long, d As Object
    Set d = NewDict()
    Set tb = New clsTable
    tb.Init T_AENDERUNG
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_TABELLE)) = T_VERTRAG And CStr(tb.Value(r, COL_FELD)) = COL_STATUS And _
           CStr(tb.Value(r, COL_QUELLE)) = modMaint.QUELLE_FORM Then d(CStr(tb.Value(r, COL_SCHLUESSEL))) = True
    Next r
    Set ManuelleStatus = d
End Function
