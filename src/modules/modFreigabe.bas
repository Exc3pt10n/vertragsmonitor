Attribute VB_Name = "modFreigabe"
'==============================================================================
' modFreigabe - Automatische Freigabe importierter Vertraege (Phase 8c, docs Kap. 11.5a)
'
' Importierte Vertraege kommen als ENTWURF. Nach jedem FLM-Import und nach dem Speichern eines Projekts
' (neue Kontierungsmuster) ergaenzt Ausfuehren je Entwurf:
'   - Projekt ueber die Kontierungsmuster (tbl_Kontierung), wenn leer
'   - Vertragsverantwortlichen = Projektverantwortlicher, wenn leer
'   - Status AKTIV, wenn Projekt, Verantwortlicher, Start, Ende und mindestens ein Tagessatz vorhanden sind;
'     ABGELAUFEN statt AKTIV, wenn das Ende vor heute liegt
' Nicht angefasst werden: Vertraege ohne IMPORT_ID (von Hand angelegt), inaktive/geloeschte Vertraege und
' Vertraege, deren Status jemand in der Maske geaendert hat (tbl_Aenderung, Feld STATUS, Quelle FORM).
' Abschaltbar ueber den Parameter FLM_AUTO_FREIGABE. Offene Entwuerfe mit Grund: Liste L_Freigabe.
'==============================================================================
Option Explicit

' Gruende, warum ein Entwurf offen bleibt (Codes; Texte ueber GrundText)
Public Const G_KEIN_PROJEKT As String = "KEIN_PROJEKT"
Public Const G_KEIN_VERANTW As String = "KEIN_VERANTW"
Public Const G_KEINE_LAUFZEIT As String = "KEINE_LAUFZEIT"
Public Const G_KEIN_SATZ As String = "KEIN_SATZ"
Public Const G_MANUELL As String = "MANUELL"
Public Const G_NICHT_IMPORTIERT As String = "NICHT_IMPORTIERT"

' Felder des Ergebnisses von Entscheide (Array, 0-basiert)
Public Const E_STATUS As Long = 0      ' neuer Status ("" = unveraendert)
Public Const E_PROJEKT As Long = 1     ' neues Projekt ("" = unveraendert)
Public Const E_VERANTW As Long = 2     ' neuer Verantwortlicher ("" = unveraendert)
Public Const E_GRUND As Long = 3       ' Grund, falls der Vertrag Entwurf bleibt ("" = freigegeben)

Private mFrei As Long                  ' Anzahl Freigaben des letzten Laufs

'------------------------------------------------------------------------------
' Regel (ohne Tabellenzugriff, testbar)
'------------------------------------------------------------------------------

' v: Vertrag (.Item / Dictionary) mit STATUS, PROJEKT_ID, VERTRAGSVERANTW, KONTIERUNG, START, ENDE, IMPORT_ID.
' musterProjekt: Projekt aus den Kontierungsmustern ("" = kein Treffer); projVerantw: Verantwortlicher dieses
' bzw. des vorhandenen Projekts; anzSaetze: Anzahl Tagessaetze; manuell: Status wurde in der Maske geaendert.
' Rueckgabe Array(Status, Projekt, Verantwortlicher, Grund) oder Empty, wenn der Vertrag kein Entwurf ist.
Public Function Entscheide(ByVal v As Object, ByVal musterProjekt As String, ByVal projVerantw As String, _
                           ByVal anzSaetze As Long, ByVal manuell As Boolean, ByVal heute As Date) As Variant
    Dim neuStatus As String, neuProj As String, neuVer As String, proj As String, ver As String, grund As String
    If UCase$(Trim$(CStr(v.Item(COL_STATUS)))) <> "ENTWURF" Then Exit Function
    If Len(Trim$(CStr(v.Item(COL_IMPORT_ID)))) = 0 Then
        Entscheide = Array("", "", "", G_NICHT_IMPORTIERT)
        Exit Function
    End If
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
        Case G_KEIN_SATZ: GrundText = modText.T("FG_KEIN_SATZ")
        Case G_MANUELL: GrundText = modText.T("FG_MANUELL")
        Case G_NICHT_IMPORTIERT: GrundText = modText.T("FG_NICHT_IMPORTIERT")
    End Select
End Function

'------------------------------------------------------------------------------
' Ausfuehren (Tabellen)
'------------------------------------------------------------------------------

' Prueft alle Entwuerfe und speichert Freigaben; Rueckgabe: Meldungstext ("" wenn abgeschaltet)
Public Function Ausfuehren() As String
    Dim tb As clsTable, r As Long, v As Object, muster As Collection, projVer As Object, saetze As Object, manuell As Object
    Dim e As Variant, rec As Object, nFrei As Long, nOffen As Long, proj As String, mp As String, vid As String
    mFrei = 0
    If Not modConfig.GetBool("FLM_AUTO_FREIGABE", True) Then Exit Function
    Set muster = modProjekt.LoadKontierungsmuster()
    Set projVer = ProjektVerantwortliche()
    Set saetze = SaetzeJeVertrag()
    Set manuell = ManuelleStatus()

    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    tb.BuildIndex COL_VERTRAG_ID
    For r = 1 To tb.RowCount
        If Not tb.IsDeleted(r) And Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) Then
            Set v = modMaint.RecordFromRow(tb, r)
            vid = CStr(v(COL_VERTRAG_ID))
            mp = ""
            If Len(Trim$(CStr(v(COL_PROJEKT_ID)))) = 0 Then
                mp = modProjekt.FindProjektForKontierung(CStr(v(COL_KONTIERUNG)), muster)
                proj = mp
            Else
                proj = Trim$(CStr(v(COL_PROJEKT_ID)))
            End If
            e = Entscheide(v, mp, CStr(projVer(proj)), CLng(saetze(vid)), manuell.Exists(vid), Date)
            If Not IsEmpty(e) Then
                If Len(e(E_PROJEKT)) > 0 Or Len(e(E_VERANTW)) > 0 Or Len(e(E_STATUS)) > 0 Then
                    Set rec = modMaint.NewRecord()
                    rec(COL_VERTRAG_ID) = vid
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
    modApp.EndBulk
    If nFrei > 0 Then modLog.LogInfo "modFreigabe", "Ausfuehren", nFrei & " Vertraege freigegeben, " & nOffen & " offen"
    mFrei = nFrei
    Ausfuehren = modText.T("FG_ERGEBNIS", CStr(nFrei), CStr(nOffen))
End Function

Public Function LetzteFreigaben() As Long
    LetzteFreigaben = mFrei
End Function

' Offene Entwuerfe fuer L_Freigabe: Collection von Array(Vertrag als Dictionary, Grund-Code)
Public Function OffeneEntwuerfe() As Collection
    Dim tb As clsTable, r As Long, v As Object, muster As Collection, projVer As Object, saetze As Object, manuell As Object
    Dim e As Variant, res As Collection, proj As String, mp As String, vid As String
    Set res = New Collection
    Set muster = modProjekt.LoadKontierungsmuster()
    Set projVer = ProjektVerantwortliche()
    Set saetze = SaetzeJeVertrag()
    Set manuell = ManuelleStatus()
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    For r = 1 To tb.RowCount
        If Not (VarType(tb.Value(r, COL_AKTIV)) = vbBoolean And tb.Value(r, COL_AKTIV) = False) Then
            Set v = modMaint.RecordFromRow(tb, r)
            vid = CStr(v(COL_VERTRAG_ID))
            mp = ""
            If Len(Trim$(CStr(v(COL_PROJEKT_ID)))) = 0 Then
                mp = modProjekt.FindProjektForKontierung(CStr(v(COL_KONTIERUNG)), muster)
                proj = mp
            Else
                proj = Trim$(CStr(v(COL_PROJEKT_ID)))
            End If
            e = Entscheide(v, mp, CStr(projVer(proj)), CLng(saetze(vid)), manuell.Exists(vid), Date)
            If Not IsEmpty(e) Then
                If Len(e(E_GRUND)) > 0 Then res.Add Array(v, CStr(e(E_GRUND)))
            End If
        End If
    Next r
    Set OffeneEntwuerfe = res
End Function

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbTextCompare
End Function

' Projekt -> Verantwortlicher (fehlende Schluessel liefern beim Lesen Empty)
Private Function ProjektVerantwortliche() As Object
    Dim tb As clsTable, r As Long, d As Object
    Set d = NewDict()
    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    For r = 1 To tb.RowCount
        d(CStr(tb.Value(r, COL_PROJEKT_ID))) = CStr(tb.Value(r, COL_VERANTWORTLICHER))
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
