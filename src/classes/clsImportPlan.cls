VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsImportPlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsImportPlan - Ergebnis der Importanalyse (was wuerde der Import tun?)
'
' Je Bereich eine Collection von Array(Aktion, Schluessel, Datensatz, Info):
'   Aktion     NEU / AENDERN / GLEICH
'   Schluessel fachlicher Schluessel aus der Datei (z. B. "4500000001/10")
'   Datensatz  Scripting.Dictionary mit den zu schreibenden Feldern
'   Info       Text fuer die Vorschau (bei AENDERN: "FELD: alt -> neu; ...")
' Meldungen: Collection von Array(Zeile, Feld, Wert, Schwere, Meldung), Schwere FEHLER oder WARNUNG.
' CATS (Periodenersatz): Data/DataRows = kuenftiger Gesamtinhalt von tbl_CATS (bereits zugeordnet),
' PeriodeVon/Bis = ersetzter Zeitraum, Stats = Zaehler und Stundensummen, Monate = Periode -> Array(alt, neu, zugeordnet).
'==============================================================================
Option Explicit

Public Lieferanten As Collection
Public Mitarbeiter As Collection
Public Vertraege As Collection
Public Konditionen As Collection
Public Zuordnungen As Collection
Public Meldungen As Collection
Public RowsRead As Long
Public RowsOk As Long
Public Data As Variant
Public DataRows As Long
Public PeriodeVon As Variant
Public PeriodeBis As Variant
Public Stats As Object
Public Monate As Object

Private Sub Class_Initialize()
    Set Lieferanten = New Collection
    Set Mitarbeiter = New Collection
    Set Vertraege = New Collection
    Set Konditionen = New Collection
    Set Zuordnungen = New Collection
    Set Meldungen = New Collection
    Set Stats = CreateObject("Scripting.Dictionary")
    Set Monate = CreateObject("Scripting.Dictionary")
End Sub

' CATS: Gesamtinhalt in die Tabelle uebernehmen bzw. Zelle setzen, ohne das (grosse) Array zu kopieren
' (Zugriff von aussen ueber plan.Data liefert eine Kopie).
Public Sub WriteDataTo(ByVal tb As clsTable)
    tb.ReplaceData Data, DataRows
End Sub

Public Sub SetDataValue(ByVal row As Long, ByVal col As Long, ByVal v As Variant)
    Data(row, col) = v
End Sub

Public Function DataValue(ByVal row As Long, ByVal col As Long) As Variant
    DataValue = Data(row, col)
End Function

Public Function AggregateData(ByVal ci As Object, ByVal st As Object) As Object
    Set AggregateData = modCatsZuord.Aggregate(Data, DataRows, ci, st)
End Function

' Bereich ueber seinen Namen (LIEFERANT, MITARBEITER, VERTRAG, KONDITION, ZUORDNUNG)
Public Function Area(ByVal bereich As String) As Collection
    Select Case UCase$(bereich)
        Case "LIEFERANT": Set Area = Lieferanten
        Case "MITARBEITER": Set Area = Mitarbeiter
        Case "VERTRAG": Set Area = Vertraege
        Case "KONDITION": Set Area = Konditionen
        Case "ZUORDNUNG": Set Area = Zuordnungen
        Case Else: Set Area = New Collection
    End Select
End Function

Public Function CountOf(ByVal bereich As String, ByVal aktion As String) As Long
    Dim it As Variant, n As Long
    For Each it In Area(bereich)
        If it(0) = aktion Then n = n + 1
    Next it
    CountOf = n
End Function

' Anzahl aller Eintraege mit dieser Aktion ueber alle Bereiche
Public Function CountAll(ByVal aktion As String) As Long
    CountAll = CountOf("LIEFERANT", aktion) + CountOf("MITARBEITER", aktion) + CountOf("VERTRAG", aktion) + _
               CountOf("KONDITION", aktion) + CountOf("ZUORDNUNG", aktion)
End Function

Public Function MessageCount(ByVal schwere As String) As Long
    Dim m As Variant, n As Long
    For Each m In Meldungen
        If m(3) = schwere Then n = n + 1
    Next m
    MessageCount = n
End Function

' Anzahl unterschiedlicher Zeilen mit Fehlern
Public Function ErrorRows() As Long
    Dim m As Variant, seen As Object
    Set seen = CreateObject("Scripting.Dictionary")
    For Each m In Meldungen
        If m(3) = "FEHLER" Then seen(CStr(m(0))) = True
    Next m
    ErrorRows = seen.Count
End Function

' Eintrag eines Bereichs ueber den Schluessel (Empty, wenn nicht vorhanden)
Public Function Find(ByVal bereich As String, ByVal key As String) As Variant
    Dim it As Variant
    For Each it In Area(bereich)
        If StrComp(CStr(it(1)), key, vbTextCompare) = 0 Then
            Find = it
            Exit Function
        End If
    Next it
End Function

Public Sub AddMessage(ByVal zeile As Variant, ByVal feld As String, ByVal wert As String, ByVal schwere As String, _
                      ByVal meldung As String)
    Meldungen.Add Array(zeile, feld, wert, schwere, meldung)
End Sub
