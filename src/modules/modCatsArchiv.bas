Attribute VB_Name = "modCatsArchiv"
'==============================================================================
' modCatsArchiv - Verdichtung alter CATS-Einzelbuchungen (docs Kap. 12.5, Risiko R10/R16)
'
' Einzelbuchungen (tbl_CATS) aelter als AUFBEWAHRUNG_MONATE_EINZEL Monate vor dem Datenstand werden entfernt;
' ihre Monatswerte in tbl_CATS_Monat bleiben und sind ab dann eingefroren:
'   - CATS_ARCHIV_BIS (JJJJMM) merkt sich den letzten verdichteten Monat,
'   - modCatsZuord.WriteMonat laesst diese Monate unveraendert (Neuzuordnung aendert sie nicht mehr),
'   - der CATS-Import uebernimmt keine Buchungen dieser Monate (Hinweis),
'   - offene Stunden dieser Monate erscheinen nicht mehr in der Klaerungsliste.
' Ablauf: Sicherung, Sperre, CATS neu zuordnen (Monatswerte aktuell), Einzelbuchungen entfernen, Grenze setzen.
'==============================================================================
Option Explicit

Public Function VerdichtetBis() As Long
    VerdichtetBis = CLng(modConfig.GetNum("CATS_ARCHIV_BIS", 0))
End Function

' Liegt die Periode (JJJJMM) im verdichteten Bereich?
Public Function IstArchiviert(ByVal per As Variant, ByVal archivBis As Long) As Boolean
    If archivBis <= 0 Then Exit Function
    If Not modMaint.IsNumberValue(per) Then Exit Function
    IstArchiviert = (CLng(per) <= archivBis)
End Function

' Letzter zu verdichtender Monat: Monat von D minus aufbewahrung Monate (D = 30.09.2026, 24 -> 202409)
Public Function Stichperiode(ByVal D As Date, ByVal aufbewahrung As Long) As Long
    Stichperiode = modCalendar.Periode(DateSerial(Year(D), Month(D) - aufbewahrung, 1))
End Function

Public Function PeriodeText(ByVal per As Long) As String
    If per <= 0 Then Exit Function
    PeriodeText = Format$(per Mod 100, "00") & "/" & (per \ 100)
End Function

' Zaehlt die Buchungen bis zur Stichperiode: Array(Anzahl, Stunden, davon offene Stunden). data/n wie tbl_CATS.ToArray.
Public Function Zaehlen(ByVal data As Variant, ByVal n As Long, ByVal cD As Long, ByVal cStd As Long, ByVal cV As Long, _
                        ByVal stich As Long) As Variant
    Dim i As Long, anz As Long, std As Double, offen As Double, h As Double
    For i = 1 To n
        If VarType(data(i, cD)) = vbDate Then
            If modCalendar.Periode(data(i, cD)) <= stich Then
                anz = anz + 1
                If modMaint.IsNumberValue(data(i, cStd)) Then h = CDbl(data(i, cStd)) Else h = 0
                std = std + h
                If Left$(CStr(data(i, cV)), Len(modCatsZuord.V_OFFEN)) = modCatsZuord.V_OFFEN Then offen = offen + h
            End If
        End If
    Next i
    Zaehlen = Array(anz, std, offen)
End Function

Public Sub Admin_Verdichten()
    Dim D As Date, stich As Long, tb As clsTable, ci As Object, data As Variant, n As Long, z As Variant
    Dim msg As String
    On Error GoTo EH
    If Not modSecurity.IsAdmin() Then
        MsgBox modText.T("UE_NUR_ADMIN"), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    D = modCalc.CurrentDatenstand()
    stich = Stichperiode(D, CLng(modConfig.GetNum("AUFBEWAHRUNG_MONATE_EINZEL", 24)))
    Set tb = New clsTable
    tb.Init T_CATS
    tb.Load
    Set ci = modCatsZuord.ColumnIndex(tb)
    n = tb.LiveCount
    data = tb.ToArray()
    z = Zaehlen(data, n, ci(COL_DATUM), ci(COL_STUNDEN), ci(COL_VERTRAG_ID), stich)
    data = Empty
    Set tb = Nothing
    If z(0) = 0 Then
        MsgBox modText.T("CA_NICHTS", PeriodeText(stich), modUI.FormatUserDate(D)), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    If MsgBox(modText.T("CA_FRAGE", CStr(z(0)), modUI.FormatUserNumber(z(1), 1), PeriodeText(stich), _
                        modUI.FormatUserNumber(z(2), 1)), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    msg = Verdichten(stich)
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modCatsArchiv", "Admin_Verdichten"
End Sub

' Verdichtet alle Monate bis stich; Rueckgabe: Meldung ("" = nicht ausgefuehrt, z. B. gesperrt)
Public Function Verdichten(ByVal stich As Long) As String
    Dim tb As clsTable, ci As Object, data As Variant, n As Long, keep() As Variant, i As Long, j As Long, k As Long
    Dim cD As Long, nc As Long, entfernt As Long, nr As Long, ds As String, gesperrt As Boolean, sicherung As String

    On Error GoTo EH
    sicherung = modFile.BackupWorkbook("vor-Verdichtung", modConfig.GetNum("SICHERUNG_ANZAHL", 10))
    If Not modSperre.Setzen(modText.T("CA_TITEL")) Then Exit Function
    gesperrt = True
    modApp.BeginBulk modText.T("CA_LAEUFT")
    ' Monatswerte mit den aktuellen Regeln aufbauen, bevor die Einzelbuchungen entfallen
    modImportCATS.Neuzuordnen

    Set tb = New clsTable
    tb.Init T_CATS
    tb.Load
    Set ci = modCatsZuord.ColumnIndex(tb)
    cD = ci(COL_DATUM)
    nc = tb.ColCount
    n = tb.LiveCount
    data = tb.ToArray()
    If n > 0 Then ReDim keep(1 To n, 1 To nc) Else ReDim keep(1 To 1, 1 To nc)
    For i = 1 To n
        If VarType(data(i, cD)) = vbDate Then
            If modCalendar.Periode(data(i, cD)) <= stich Then
                entfernt = entfernt + 1
                GoTo Naechste
            End If
        End If
        k = k + 1
        For j = 1 To nc
            keep(k, j) = data(i, j)
        Next j
Naechste:
    Next i
    data = Empty
    tb.ReplaceData keep, k
    tb.Flush
    Set tb = Nothing
    If stich > VerdichtetBis() Then modConfig.SetValue "CATS_ARCHIV_BIS", stich
    modListen.RefreshKlaerung
    modApp.EndBulk
    modSperre.Loesen
    gesperrt = False
    modLog.LogInfo "modCatsArchiv", "Verdichten", entfernt & " Einzelbuchungen bis " & stich & " verdichtet, " & k & " bleiben"
    Verdichten = modText.T("CA_FERTIG", CStr(entfernt), PeriodeText(stich), CStr(k), sicherung)
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    modApp.EndBulk True
    If gesperrt Then modSperre.Loesen
    Err.Raise nr, "modCatsArchiv.Verdichten", ds
End Function
