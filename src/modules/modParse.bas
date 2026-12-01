Attribute VB_Name = "modParse"
'==============================================================================
' modParse - Robustes Einlesen von Werten aus SAP-Exporten (docs Kap. 11/12)
'
' Unabhaengig vom Gebietsschema des PCs: Zahlen werden selbst zerlegt und mit
' Val() (immer Punkt als Dezimaltrennzeichen) umgewandelt.
'
' Formate (Spalte FORMAT in tbl_ImportMapping):
'   ZAHL_DE   1.234,56   (Punkt = Tausender, Komma = Dezimal)
'   ZAHL_EN   1,234.56
'   ZAHL_SAP  wie ZAHL_DE, zusaetzlich nachgestelltes Minus "120,00-"
'   ""/AUTO   Erkennung: letztes Trennzeichen = Dezimal, Tausendergruppen haben genau 3 Ziffern
'   DATUM_DE  31.12.2026 / 1.2.26     DATUM_SAP 20261231     ISO 2026-12-31
' Ein nachgestelltes Minus wird in allen Zahlenformaten akzeptiert.
'==============================================================================
Option Explicit

Public Function IsBlank(ByVal v As Variant) As Boolean
    If IsEmpty(v) Or IsNull(v) Then
        IsBlank = True
    ElseIf IsError(v) Then
        IsBlank = False
    Else
        IsBlank = (Len(NormText(v)) = 0)
    End If
End Function

' Text bereinigen: Trim, geschuetzte Leerzeichen und Tabulatoren entfernen.
Public Function NormText(ByVal v As Variant) As String
    Dim s As String
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    s = CStr(v)
    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, vbTab, " ")
    NormText = Trim$(s)
End Function

' Vergleichsschluessel: Zahlen ohne Nachkommastellen, reine Ziffernfolgen ohne
' fuehrende Nullen ("00012345" und 12345 ergeben "12345").
Public Function NormKey(ByVal v As Variant) As String
    Dim s As String, i As Long
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    If VarType(v) <> vbString And IsNumeric(v) Then
        If CDbl(v) = Fix(CDbl(v)) Then
            NormKey = Format$(CDbl(v), "0")
            Exit Function
        End If
    End If
    s = NormText(v)
    If IsAllDigits(s) Then
        i = 1
        Do While i < Len(s) And Mid$(s, i, 1) = "0"
            i = i + 1
        Loop
        s = Mid$(s, i)
    End If
    NormKey = s
End Function

'------------------------------------------------------------------------------
' Zahlen
'------------------------------------------------------------------------------

Public Function TryParseNumber(ByVal v As Variant, ByVal fmt As String, ByRef result As Double) As Boolean
    Dim s As String, neg As Boolean, decSep As String, grpSep As String

    result = 0
    If IsError(v) Or IsBlank(v) Then Exit Function
    If VarType(v) <> vbString And IsNumeric(v) Then
        result = CDbl(v)
        TryParseNumber = True
        Exit Function
    End If

    s = Replace(NormText(v), " ", "")
    If Right$(s, 1) = "-" Then
        neg = True
        s = Left$(s, Len(s) - 1)
    ElseIf Left$(s, 1) = "-" Then
        neg = True
        s = Mid$(s, 2)
    ElseIf Left$(s, 1) = "+" Then
        s = Mid$(s, 2)
    End If
    If Len(s) = 0 Then Exit Function

    Select Case UCase$(fmt)
        Case "ZAHL_DE", "ZAHL_SAP"
            decSep = ","
            grpSep = "."
        Case "ZAHL_EN"
            decSep = "."
            grpSep = ","
        Case Else
            DetectSeparators s, decSep, grpSep
    End Select

    ' Sonderfall: nur das Gruppentrennzeichen kommt genau einmal vor und ihm folgen
    ' nicht genau 3 Ziffern -> es ist in Wahrheit ein Dezimaltrennzeichen ("7.5" bei ZAHL_DE).
    If InStr(s, decSep) = 0 And CountChar(s, grpSep) = 1 Then
        If Len(s) - InStr(s, grpSep) <> 3 Then
            s = Replace(s, grpSep, decSep)
        End If
    End If

    If Not ValidGroups(s, decSep, grpSep) Then Exit Function
    s = Replace(s, grpSep, "")
    If CountChar(s, decSep) > 1 Then Exit Function
    s = Replace(s, decSep, ".")
    If Not IsPlainNumber(s) Then Exit Function

    result = Val(s)
    If neg Then result = -result
    TryParseNumber = True
End Function

Private Sub DetectSeparators(ByVal s As String, ByRef decSep As String, ByRef grpSep As String)
    Dim pc As Long, pd As Long
    pc = InStrRev(s, ",")
    pd = InStrRev(s, ".")
    If pc > 0 And pd > 0 Then
        If pc > pd Then
            decSep = ","
            grpSep = "."
        Else
            decSep = "."
            grpSep = ","
        End If
    ElseIf pc > 0 Then
        ' "1,5" -> Dezimal; "1,234,567" -> Gruppe
        If CountChar(s, ",") > 1 Then
            decSep = "."
            grpSep = ","
        Else
            decSep = ","
            grpSep = "."
        End If
    Else
        If CountChar(s, ".") > 1 Then
            decSep = ","
            grpSep = "."
        Else
            decSep = "."
            grpSep = ","
        End If
    End If
End Sub

' Jede Tausendergruppe nach einem Gruppentrennzeichen muss genau 3 Ziffern haben.
Private Function ValidGroups(ByVal s As String, ByVal decSep As String, ByVal grpSep As String) As Boolean
    Dim intPart As String, parts As Variant, i As Long, p As Long
    p = InStr(s, decSep)
    If p > 0 Then
        intPart = Left$(s, p - 1)
        If InStr(Mid$(s, p + 1), grpSep) > 0 Then Exit Function
    Else
        intPart = s
    End If
    If InStr(intPart, grpSep) = 0 Then
        ValidGroups = True
        Exit Function
    End If
    parts = Split(intPart, grpSep)
    If Len(parts(0)) = 0 Or Len(parts(0)) > 3 Then Exit Function
    For i = 1 To UBound(parts)
        If Len(parts(i)) <> 3 Then Exit Function
    Next i
    ValidGroups = True
End Function

Private Function IsPlainNumber(ByVal s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digits As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch >= "0" And ch <= "9" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next i
    IsPlainNumber = (digits > 0 And dots <= 1)
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Private Function CountChar(ByVal s As String, ByVal ch As String) As Long
    If Len(ch) = 0 Then Exit Function
    CountChar = (Len(s) - Len(Replace(s, ch, ""))) \ Len(ch)
End Function

'------------------------------------------------------------------------------
' Datum
'------------------------------------------------------------------------------

Public Function TryParseDate(ByVal v As Variant, ByVal fmt As String, ByRef result As Date) As Boolean
    Dim s As String, p As Variant, y As Long, m As Long, d As Long, sp As Long

    result = 0
    If IsError(v) Or IsBlank(v) Then Exit Function
    If VarType(v) = vbDate Then
        result = Int(v)               ' Uhrzeit abschneiden (sonst ist 31.12. 08:00 "nach" dem 31.12.)
        TryParseDate = True
        Exit Function
    End If
    If VarType(v) <> vbString And IsNumeric(v) Then
        ' Excel-Seriennummer
        If CDbl(v) >= 1 And CDbl(v) < 2958466 Then
            result = CDate(Int(CDbl(v)))
            TryParseDate = True
        End If
        Exit Function
    End If

    s = NormText(v)
    sp = InStr(s, " ")
    If sp > 0 Then s = Left$(s, sp - 1)   ' Uhrzeit abschneiden

    If Len(s) = 8 And IsAllDigits(s) Then
        y = CLng(Left$(s, 4))
        m = CLng(Mid$(s, 5, 2))
        d = CLng(Right$(s, 2))
    ElseIf s Like "####-#*-#*" Then
        p = Split(s, "-")
        If UBound(p) <> 2 Then Exit Function
        If Not (IsAllDigits(CStr(p(0))) And IsAllDigits(CStr(p(1))) And IsAllDigits(CStr(p(2)))) Then Exit Function
        y = CLng(p(0))
        m = CLng(p(1))
        d = CLng(p(2))
    ElseIf InStr(s, ".") > 0 Then
        p = Split(s, ".")
        If UBound(p) <> 2 Then Exit Function
        If Not (IsAllDigits(CStr(p(0))) And IsAllDigits(CStr(p(1))) And IsAllDigits(CStr(p(2)))) Then Exit Function
        d = CLng(p(0))
        m = CLng(p(1))
        y = CLng(p(2))
        If Len(CStr(p(2))) <= 2 Then
            If y < 50 Then y = y + 2000 Else y = y + 1900
        End If
    Else
        Exit Function
    End If

    If y < 1900 Or y > 9999 Or m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    result = DateSerial(y, m, d)
    If Year(result) <> y Or Month(result) <> m Or Day(result) <> d Then
        result = 0
        Exit Function
    End If
    TryParseDate = True
End Function
