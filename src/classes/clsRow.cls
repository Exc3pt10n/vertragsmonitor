VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsRow - Schlanker Datensatz: Werte als Array, Spaltenindex gemeinsam fuer alle Zeilen einer Tabelle.
'
' Ersatz fuer ein Scripting.Dictionary je Zeile in Massenverarbeitungen: CreateObject kostet ~0,3 ms,
' eine VBA-Klasse nur Mikrosekunden (Performance-Test 01.12.2026). Zugriff wie beim Dictionary ueber
' .Item(name) / .Exists(name) / .Keys - Code mit .Item funktioniert fuer beide.
' Kein Standardmember (der Build uebernimmt keine Attribute), daher immer .Item(...) schreiben.
'
'   Set idx = clsRowIndex-Dictionary (Name -> Position 0..n-1, vbTextCompare)
'   Set r = New clsRow: r.Init idx                 ' leere Zeile (Ergebnisse)
'   Set r = New clsRow: r.InitValues idx, werte    ' Zeile mit Werten (Tabelle)
'
' Unbekannte Felder: Lesen liefert Empty, Schreiben loest einen Fehler aus (Tippfehler fallen auf).
'==============================================================================
Option Explicit

Private mIdx As Object
Private mVals() As Variant

Public Sub Init(ByVal idx As Object)
    Set mIdx = idx
    If idx.Count > 0 Then ReDim mVals(0 To idx.Count - 1) Else ReDim mVals(0 To 0)
End Sub

' werte: 1D-Array (0-basiert) in der Reihenfolge des Index
Public Sub InitValues(ByVal idx As Object, ByRef werte() As Variant)
    Set mIdx = idx
    mVals = werte
End Sub

Public Property Get Item(ByVal key As Variant) As Variant
    Dim i As Long
    If Not mIdx.Exists(key) Then Exit Property
    i = mIdx(key)
    If IsObject(mVals(i)) Then Set Item = mVals(i) Else Item = mVals(i)
End Property

Public Property Let Item(ByVal key As Variant, ByVal v As Variant)
    If Not mIdx.Exists(key) Then Err.Raise 5, "clsRow", "Unbekanntes Feld: " & CStr(key)
    mVals(mIdx(key)) = v
End Property

Public Property Set Item(ByVal key As Variant, ByVal v As Variant)
    If Not mIdx.Exists(key) Then Err.Raise 5, "clsRow", "Unbekanntes Feld: " & CStr(key)
    Set mVals(mIdx(key)) = v
End Property

Public Function Exists(ByVal key As Variant) As Boolean
    Exists = mIdx.Exists(key)
End Function

Public Function Keys() As Variant
    Keys = mIdx.Keys
End Function

' Wert leeren (Gegenstueck zu Dictionary.Remove; das Feld bleibt Teil des Index)
Public Sub Remove(ByVal key As Variant)
    If mIdx.Exists(key) Then mVals(mIdx(key)) = Empty
End Sub
