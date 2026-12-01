Attribute VB_Name = "modBootstrap"
'==============================================================================
' modBootstrap - Build und Export des Vertragsmonitors aus dem Git-Repository
'
' Einziges Modul, das von Hand in eine leere .xlsm importiert wird.
'   Build_Run        Repository-Ordner waehlen, VBA-Code importieren, Blaetter und
'                    Tabellen aus schema/*.csv anlegen bzw. ergaenzen, Vorbelegungen
'                    laden, Selbsttest ausfuehren, Protokoll nach tests/results.
'   Build_ExportAll  VBA-Code aus der Datei zurueck ins Repository schreiben.
'
' Voraussetzung: Trust Center > Makroeinstellungen > "Zugriff auf das
' VBA-Projektobjektmodell vertrauen" (nur auf dem Entwickler-PC noetig).
'
' Das Modul ist bewusst unabhaengig vom uebrigen Code. Ein erneuter Build ist
' idempotent: vorhandene Daten bleiben erhalten, fehlende Spalten werden ergaenzt,
' Vorbelegungen nur eingefuegt, wenn ihr Schluessel fehlt.
'==============================================================================
Option Explicit

Private Const BOOT_NAME As String = "modBootstrap"
' Bei jeder Aenderung an diesem Modul erhoehen: Build_Run bricht ab, wenn das
' Modul im Repository neuer ist (der Build kann sich nicht selbst ersetzen).
Private Const BOOT_VERSION As Long = 5
Private Const SCHEMA_MODULE As String = "modSchema"
Private Const REPO_NAME_KEY As String = "BUILD_REPO_PATH"
Private Const SHEET_PWD As String = ""          ' identisch mit modApp.SHEET_PWD
Private Const TABLE_STYLE As String = "TableStyleLight9"

Private mLog As Collection
Private mWarn As Long
Private mErr As Long
Private mRepo As String
Private mSheets As Collection   ' Elemente: Array(Blatt, Tabelle, Beschreibung)
Private mCols As Object         ' Dictionary: Tabelle -> Collection von Array(Spalte, Typ, Schluessel)

'==============================================================================
' Oeffentliche Makros
'==============================================================================

Public Sub Build_Run()
    Dim t0 As Double, reportPath As String, msg As String
    Dim repoKeep As String, logKeep As Collection

    Set mLog = New Collection
    mWarn = 0
    mErr = 0
    t0 = Timer

    If LCase$(Right$(ThisWorkbook.Name, 5)) <> ".xlsm" Then
        MsgBox "Bitte die Datei zuerst als Excel-Arbeitsmappe mit Makros (*.xlsm) speichern.", vbExclamation, "Build"
        Exit Sub
    End If
    If Not CheckVbaAccess() Then Exit Sub
    mRepo = AskRepoPath()
    If Len(mRepo) = 0 Then Exit Sub
    If Not BootstrapIsCurrent() Then Exit Sub

    If MsgBox("Build aus dem Repository:" & vbLf & mRepo & vbLf & vbLf & _
              "Alle VBA-Module (ausser " & BOOT_NAME & ") werden neu aus dem Repository geladen." & vbLf & _
              "Nicht exportierte Aenderungen im VBA-Editor gehen dabei verloren " & _
              "(vorher Build_ExportAll ausfuehren)." & vbLf & vbLf & _
              "Daten in den Tabellen bleiben erhalten." & vbLf & vbLf & "Fortfahren?", _
              vbQuestion + vbOKCancel, "Vertragsmonitor Build") <> vbOK Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    On Error GoTo EH

    Info "Build gestartet " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Info "Repository-Ordner: " & FolderName(mRepo)
    Info "Excel " & Application.Version & " (Build " & Application.Build & ")"

    ' Code zuerst importieren: Aenderungen am laufenden VBA-Projekt koennen
    ' Modulvariablen zuruecksetzen. Zustand daher lokal sichern und wiederherstellen.
    Info "--- 1 VBA-Code importieren"
    repoKeep = mRepo
    Set logKeep = mLog
    ImportCode
    RestoreState repoKeep, logKeep
    Info "--- 1b Formulare erzeugen"
    BuildForms repoKeep
    RestoreState repoKeep, logKeep
    Info "--- 2 Schema lesen"
    LoadSchema
    Info "--- 3 Blaetter anlegen"
    EnsureSheets
    Info "--- 4 Tabellen anlegen/ergaenzen"
    EnsureTables
    Info "--- 5 Vorbelegungen laden"
    LoadSeeds
    Info "--- 6 Schemaversion setzen und aufraeumen"
    SetSchemaVersion
    CleanupSheets
    Info "--- 7 Anwendung initialisieren und Selbsttest"
    RunAfterBuild
    GoTo Finish

EH:
    If Len(mRepo) = 0 Then mRepo = repoKeep
    If mLog Is Nothing And Not logKeep Is Nothing Then Set mLog = logKeep
    Fail "Abbruch in Build_Run: Fehler " & Err.Number & " - " & Err.Description
    Resume Finish

Finish:
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Info "Dauer: " & Format$(Timer - t0, "0.0") & " s"
    Info "ERGEBNIS: " & IIf(mErr = 0, "OK", "FEHLER") & " (" & mErr & " Fehler, " & mWarn & " Warnungen)"
    reportPath = WriteReport()
    ThisWorkbook.Save
    On Error GoTo 0

    msg = "Build " & IIf(mErr = 0, "erfolgreich", "mit FEHLERN") & " beendet." & vbLf & vbLf & _
          mErr & " Fehler, " & mWarn & " Warnungen." & vbLf & vbLf
    If Len(reportPath) > 0 Then
        msg = msg & "Protokoll: tests\results\" & Dir$(reportPath)
    Else
        msg = msg & "Protokoll konnte nicht geschrieben werden - siehe Direktfenster (Strg+G)."
    End If
    MsgBox msg, IIf(mErr = 0, vbInformation, vbExclamation), "Vertragsmonitor Build"
End Sub

Public Sub Build_ExportAll()
    Dim vbp As Object, comp As Object, n As Long, target As String

    If Not CheckVbaAccess() Then Exit Sub
    mRepo = AskRepoPath()
    If Len(mRepo) = 0 Then Exit Sub
    On Error GoTo EH

    Set vbp = ThisWorkbook.VBProject
    For Each comp In vbp.VBComponents
        target = ""
        Select Case comp.Type
            Case 1  ' Standardmodul
                If comp.Name = BOOT_NAME Then
                    target = mRepo & "\build\" & comp.Name & ".bas"
                ElseIf comp.Name <> SCHEMA_MODULE Then   ' modSchema wird generiert
                    target = mRepo & "\src\modules\" & comp.Name & ".bas"
                End If
            Case 2  ' Klassenmodul
                target = mRepo & "\src\classes\" & comp.Name & ".cls"
            Case 3  ' UserForm: nur der Code; das Layout steht in schema\forms\*.csv
                ExportFormCode comp, mRepo & "\src\forms\" & comp.Name & ".bas"
                n = n + 1
            Case 100 ' Dokumentmodul
                If comp.Name = ThisWorkbook.CodeName Then
                    ExportWorkbookModule comp, mRepo & "\src\workbook\ThisWorkbook.cls"
                    n = n + 1
                ElseIf comp.CodeModule.CountOfLines > 0 Then
                    Debug.Print "Hinweis: Blattmodul " & comp.Name & " enthaelt Code und wird nicht exportiert."
                End If
        End Select
        If Len(target) > 0 Then
            EnsureFolder ParentFolder(target)
            If Len(Dir$(target)) > 0 Then Kill target
            comp.Export target
            n = n + 1
        End If
    Next comp

    MsgBox n & " Module exportiert nach" & vbLf & mRepo & vbLf & vbLf & _
           "Vor dem Commit im Repository ausfuehren:  python3 tools/check_all.py", vbInformation, "Export"
    Exit Sub
EH:
    MsgBox "Export abgebrochen: " & Err.Number & " - " & Err.Description, vbCritical, "Export"
End Sub

'==============================================================================
' Build-Schritte
'==============================================================================

Private Sub LoadSchema()
    Dim rows As Collection, hdr As Variant, r As Variant, i As Long, t As String

    Set rows = ReadCsv(mRepo & "\schema\sheets.csv")
    hdr = rows(1)
    Set mSheets = New Collection
    For i = 2 To rows.Count
        r = rows(i)
        mSheets.Add Array(Fld(r, hdr, "BLATT"), Fld(r, hdr, "TABELLE"), Fld(r, hdr, "BESCHREIBUNG"))
    Next i

    Set rows = ReadCsv(mRepo & "\schema\columns.csv")
    hdr = rows(1)
    Set mCols = CreateObject("Scripting.Dictionary")
    For i = 2 To rows.Count
        r = rows(i)
        t = Fld(r, hdr, "TABELLE")
        If Not mCols.Exists(t) Then mCols.Add t, New Collection
        mCols(t).Add Array(Fld(r, hdr, "SPALTE"), Fld(r, hdr, "TYP"), Fld(r, hdr, "SCHLUESSEL"))
    Next i
    Info mSheets.Count & " Blaetter, " & mCols.Count & " Tabellen, " & (rows.Count - 1) & " Spalten im Schema"
End Sub

Private Sub ImportCode()
    ' Vorhandene Module werden IM PLATZ ersetzt (CodeModule), nicht entfernt und neu
    ' importiert: VBComponents.Remove wirkt erst nach Makroende. Alte und neue Module
    ' wuerden sonst gleichzeitig existieren und "Mehrdeutiger Name" ausloesen.
    Dim vbp As Object, comp As Object, i As Long, repoFiles As Object, key As Variant
    Dim fileInfo As Variant, nm As String

    Set vbp = ThisWorkbook.VBProject
    Set repoFiles = CreateObject("Scripting.Dictionary")
    repoFiles.CompareMode = vbTextCompare
    CollectFiles repoFiles, mRepo & "\src\modules", "bas", 1
    CollectFiles repoFiles, mRepo & "\src\classes", "cls", 2
    CollectFiles repoFiles, mRepo & "\tests\vba", "bas", 1

    ' 1. Module, die es im Repository nicht mehr gibt (oder deren Typ sich geaendert hat), entfernen
    For i = vbp.VBComponents.Count To 1 Step -1
        Set comp = vbp.VBComponents(i)
        If (comp.Type = 1 Or comp.Type = 2) And comp.Name <> BOOT_NAME Then
            nm = comp.Name
            If Not repoFiles.Exists(nm) Then
                RemoveComponent vbp, comp
                Warn "Modul entfernt (nicht mehr im Repository): " & nm & _
                     " - bei Kompilierfehlern Excel schliessen, Datei neu oeffnen und Build wiederholen"
            ElseIf repoFiles(nm)(1) <> comp.Type Then
                RemoveComponent vbp, comp
                Warn "Modul " & nm & " hat den Typ gewechselt und wird neu importiert - " & _
                     "bei Kompilierfehlern Build in neu geoeffneter Datei wiederholen"
            End If
        End If
    Next i

    ' 2. vorhandene Module ersetzen, neue importieren
    For Each key In repoFiles.Keys
        fileInfo = repoFiles(key)
        Set comp = Nothing
        On Error Resume Next
        Set comp = vbp.VBComponents(CStr(key))
        On Error GoTo 0
        If comp Is Nothing Then
            Set comp = vbp.VBComponents.Import(CStr(fileInfo(0)))
            If comp.Name <> CStr(key) Then
                Fail "Modulname " & comp.Name & " passt nicht zur Datei " & key
            ElseIf comp.Type <> CLng(fileInfo(1)) Then
                Fail "Datei " & key & " wurde nicht als erwarteter Modultyp importiert (Klassen-Header pruefen)"
            Else
                Info "importiert: " & key
            End If
        Else
            ReplaceCode comp, CStr(fileInfo(0))
            Info "aktualisiert: " & key
        End If
    Next key

    ' 3. Arbeitsmappen-Modul (heisst in deutschem Excel "DieseArbeitsmappe")
    If Len(Dir$(mRepo & "\src\workbook\ThisWorkbook.cls")) > 0 Then
        ReplaceCode vbp.VBComponents(ThisWorkbook.CodeName), mRepo & "\src\workbook\ThisWorkbook.cls"
        Info "Arbeitsmappen-Code eingefuegt in " & ThisWorkbook.CodeName
    Else
        Warn "Datei fehlt: src\workbook\ThisWorkbook.cls"
    End If
End Sub

' Erzeugt bzw. aktualisiert alle UserForms aus schema\forms\*.csv.
' Vorhandene Formulare werden nicht entfernt (Remove wirkt erst nach Makroende),
' sondern geleert und neu befuellt. Der Code kommt aus src\forms\<Name>.bas.
' Stellt Repo-Pfad, Protokoll und Zaehler wieder her, falls Aenderungen am laufenden
' VBA-Projekt die Modulvariablen zurueckgesetzt haben. Zaehler kommen aus dem Protokoll.
Private Sub RestoreState(ByVal repo As String, ByVal logKeep As Collection)
    Dim l As Variant
    mRepo = repo
    Set mLog = logKeep
    mWarn = 0
    mErr = 0
    For Each l In mLog
        If Left$(l, 4) = "WARN" Then mWarn = mWarn + 1
        If Left$(l, 6) = "FEHLER" Then mErr = mErr + 1
    Next l
End Sub

Private Sub BuildForms(ByVal repo As String)
    Dim folder As String, f As String, files As Collection, i As Long
    folder = repo & "\schema\forms"
    If Not FolderExists(folder) Then
        Info "Ordner nicht vorhanden (ok): schema\forms"
        Exit Sub
    End If
    Set files = New Collection
    f = Dir$(folder & "\*.csv")
    Do While Len(f) > 0
        files.Add f
        f = Dir$()
    Loop
    For i = 1 To files.Count
        BuildForm folder & "\" & files(i), repo
    Next i
End Sub

Private Sub BuildForm(ByVal path As String, ByVal repo As String)
    Dim rows As Collection, hdr As Variant, r As Variant, i As Long, vbp As Object, comp As Object
    Dim des As Object, formName As String, ctls As Object, ctl As Object, container As Object
    Dim typ As String, codePath As String, n As Long

    Set rows = ReadCsv(path)
    hdr = rows(1)
    If rows.Count < 2 Then
        Fail "Formulardatei ohne Inhalt: " & FolderName(path)
        Exit Sub
    End If
    r = rows(2)
    If UCase$(Fld(r, hdr, "TYP")) <> "FORM" Then
        Fail "Erste Zeile muss TYP=FORM sein: " & FolderName(path)
        Exit Sub
    End If
    formName = Fld(r, hdr, "NAME")

    Set vbp = ThisWorkbook.VBProject
    Set comp = Nothing
    On Error Resume Next
    Set comp = vbp.VBComponents(formName)
    On Error GoTo 0
    If comp Is Nothing Then
        Set comp = vbp.VBComponents.Add(3)   ' vbext_ct_MSForm
        comp.Name = formName
    ElseIf comp.Type <> 3 Then
        Fail "Komponente " & formName & " existiert, ist aber kein Formular"
        Exit Sub
    End If

    Set des = comp.Designer
    If des Is Nothing Then
        Fail "Formular " & formName & ": Designer nicht verfuegbar. Bitte im VBA-Editor alle " & _
             "Formularfenster schliessen und den Build wiederholen."
        Exit Sub
    End If
    ClearDesigner des

    comp.Properties("Caption").Value = Fld(r, hdr, "CAPTION")
    comp.Properties("Width").Value = Val(Fld(r, hdr, "WIDTH"))
    comp.Properties("Height").Value = Val(Fld(r, hdr, "HEIGHT"))
    ApplyFormProps comp, Fld(r, hdr, "EIGENSCHAFTEN")

    Set ctls = CreateObject("Scripting.Dictionary")
    ctls.CompareMode = vbTextCompare
    For i = 3 To rows.Count
        r = rows(i)
        typ = UCase$(Fld(r, hdr, "TYP"))
        Set container = ResolveContainer(des, ctls, Fld(r, hdr, "PARENT"))
        If container Is Nothing Then
            Fail "Formular " & formName & ": Container '" & Fld(r, hdr, "PARENT") & "' fuer " & Fld(r, hdr, "NAME") & " fehlt"
        Else
            Set ctl = container.Add(ProgId(typ), Fld(r, hdr, "NAME"), True)
            ctl.Left = Val(Fld(r, hdr, "LEFT"))
            ctl.Top = Val(Fld(r, hdr, "TOP"))
            ctl.Width = Val(Fld(r, hdr, "WIDTH"))
            ctl.Height = Val(Fld(r, hdr, "HEIGHT"))
            If Len(Fld(r, hdr, "CAPTION")) > 0 Then ctl.Caption = Fld(r, hdr, "CAPTION")
            ApplyControlProps ctl, typ, Fld(r, hdr, "EIGENSCHAFTEN")
            ctls.Add Fld(r, hdr, "NAME"), ctl
            n = n + 1
        End If
    Next i

    codePath = repo & "\src\forms\" & formName & ".bas"
    If Len(Dir$(codePath)) > 0 Then
        ReplaceCode comp, codePath
    Else
        Warn "Kein Code fuer Formular " & formName & " (src\forms\" & formName & ".bas)"
    End If
    Info "Formular erzeugt: " & formName & " (" & n & " Steuerelemente)"
End Sub

Private Sub ClearDesigner(ByVal des As Object)
    Dim guard As Long, i As Long
    ' verschachtelte Elemente verschwinden mit ihrem Container; daher mehrere Durchlaeufe
    Do While des.Controls.Count > 0 And guard < 20
        For i = des.Controls.Count - 1 To 0 Step -1
            On Error Resume Next
            des.Controls.Remove des.Controls(i).Name
            On Error GoTo 0
        Next i
        guard = guard + 1
    Loop
End Sub

' Liefert die Controls-Sammlung des Ziels: Formular, Frame oder MultiPage-Seite ("mpg:1").
Private Function ResolveContainer(ByVal des As Object, ByVal ctls As Object, ByVal parent As String) As Object
    Dim p As Long, nm As String, idx As Long
    If Len(parent) = 0 Then
        Set ResolveContainer = des.Controls
        Exit Function
    End If
    p = InStr(parent, ":")
    If p > 0 Then
        nm = Left$(parent, p - 1)
        idx = CLng(Val(Mid$(parent, p + 1)))
        If ctls.Exists(nm) Then Set ResolveContainer = ctls(nm).Pages(idx).Controls
    ElseIf ctls.Exists(parent) Then
        Set ResolveContainer = ctls(parent).Controls
    End If
End Function

Private Function ProgId(ByVal typ As String) As String
    Select Case typ
        Case "LABEL": ProgId = "Forms.Label.1"
        Case "TEXTBOX": ProgId = "Forms.TextBox.1"
        Case "COMBOBOX": ProgId = "Forms.ComboBox.1"
        Case "LISTBOX": ProgId = "Forms.ListBox.1"
        Case "COMMANDBUTTON": ProgId = "Forms.CommandButton.1"
        Case "CHECKBOX": ProgId = "Forms.CheckBox.1"
        Case "OPTIONBUTTON": ProgId = "Forms.OptionButton.1"
        Case "FRAME": ProgId = "Forms.Frame.1"
        Case "MULTIPAGE": ProgId = "Forms.MultiPage.1"
        Case Else: Err.Raise vbObjectError + 903, "modBootstrap", "Unbekannter Steuerelementtyp " & typ
    End Select
End Function

Private Sub ApplyFormProps(ByVal comp As Object, ByVal props As String)
    Dim parts As Variant, i As Long, p As Long, key As String
    If Len(props) = 0 Then Exit Sub
    parts = Split(props, "|")
    For i = LBound(parts) To UBound(parts)
        p = InStr(parts(i), "=")
        If p > 0 Then
            key = Trim$(Left$(parts(i), p - 1))
            On Error Resume Next
            comp.Properties(key).Value = PropValue(Mid$(parts(i), p + 1))
            If Err.Number <> 0 Then Warn "Formulareigenschaft " & key & " nicht gesetzt: " & Err.Description
            On Error GoTo 0
        End If
    Next i
End Sub

Private Sub ApplyControlProps(ByVal ctl As Object, ByVal typ As String, ByVal props As String)
    Dim parts As Variant, i As Long, p As Long, key As String, v As Variant, pages As Variant, j As Long
    If Len(props) = 0 Then Exit Sub
    parts = Split(props, "|")
    For i = LBound(parts) To UBound(parts)
        p = InStr(parts(i), "=")
        If p > 0 Then
            key = Trim$(Left$(parts(i), p - 1))
            v = PropValue(Mid$(parts(i), p + 1))
            On Error Resume Next
            Select Case LCase$(key)
                Case "fontsize": ctl.Font.Size = v
                Case "fontbold": ctl.Font.Bold = v
                Case "pages"
                    ' MultiPage: Seiten mit Beschriftungen, getrennt durch ","
                    pages = Split(CStr(v), ",")
                    Do While ctl.Pages.Count > 0
                        ctl.Pages.Remove 0
                    Loop
                    For j = LBound(pages) To UBound(pages)
                        ctl.Pages.Add "pg" & j, Trim$(pages(j))
                    Next j
                Case Else: CallByName ctl, key, VbLet, v
            End Select
            If Err.Number <> 0 Then Warn "Eigenschaft " & key & " fuer " & ctl.Name & " nicht gesetzt: " & Err.Description
            On Error GoTo 0
        End If
    Next i
End Sub

' "True"/"False" -> Boolean, reine Zahl -> Double (Punkt als Dezimaltrennzeichen), sonst Text.
Private Function PropValue(ByVal s As String) As Variant
    Dim i As Long, ch As String, numeric As Boolean
    s = Trim$(s)
    If LCase$(s) = "true" Then
        PropValue = True
    ElseIf LCase$(s) = "false" Then
        PropValue = False
    Else
        numeric = (Len(s) > 0)
        For i = 1 To Len(s)
            ch = Mid$(s, i, 1)
            If Not (ch Like "#" Or ch = "." Or (ch = "-" And i = 1)) Then numeric = False
        Next i
        If numeric Then
            PropValue = Val(s)
        Else
            PropValue = s
        End If
    End If
End Function

' Sammelt Dateien eines Ordners: Modulname -> Array(Pfad, erwarteter Typ)
Private Sub CollectFiles(ByVal d As Object, ByVal folder As String, ByVal ext As String, ByVal compType As Long)
    Dim f As String
    If Not FolderExists(folder) Then
        Info "Ordner nicht vorhanden (ok): " & Mid$(folder, Len(mRepo) + 2)
        Exit Sub
    End If
    f = Dir$(folder & "\*." & ext)
    Do While Len(f) > 0
        d(Left$(f, InStrRev(f, ".") - 1)) = Array(folder & "\" & f, compType)
        f = Dir$()
    Loop
End Sub

Private Sub RemoveComponent(ByVal vbp As Object, ByVal comp As Object)
    ' sofort umbenennen, damit der Name frei ist (Remove wirkt erst nach Makroende)
    comp.Name = Left$(comp.Name, 20) & "_alt" & Format$(Timer * 100, "0")
    vbp.VBComponents.Remove comp
End Sub

' Ersetzt den Code eines Moduls durch den Inhalt der Datei (ohne Kopf- und Attributzeilen).
' Hinweis: Klassenattribute (z. B. VB_PredeclaredId) werden dabei nicht geaendert.
Private Sub ReplaceCode(ByVal comp As Object, ByVal path As String)
    Dim cm As Object, body As String
    body = CodeBody(path)
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString body
End Sub

' Liefert den Code einer exportierten Moduldatei ohne VERSION/BEGIN/END/Attribute-Kopf.
Private Function CodeBody(ByVal path As String) As String
    Dim lines As Variant, i As Long, body As String, started As Boolean, l As String
    lines = Split(Replace(ReadText(path), vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        l = lines(i)
        If Not started Then
            If Not (l Like "VERSION *" Or l = "BEGIN" Or l Like "  *" Or l = "END" Or l Like "Attribute *") Then
                started = True
            End If
        End If
        If started Then body = body & l & vbCrLf
    Next i
    Do While Right$(body, 4) = vbCrLf & vbCrLf
        body = Left$(body, Len(body) - 2)
    Loop
    CodeBody = body
End Function

Private Sub EnsureSheets()
    Dim s As Variant, ws As Worksheet, prev As Worksheet

    For Each s In mSheets
        Set ws = GetSheet(CStr(s(0)))
        If ws Is Nothing Then
            Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            ws.Name = CStr(s(0))
            Info "Blatt angelegt: " & s(0)
        End If
        If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
        If ws.ProtectContents Then ws.Unprotect Password:=SHEET_PWD
    Next s

    ' Reihenfolge gemaess sheets.csv
    For Each s In mSheets
        Set ws = GetSheet(CStr(s(0)))
        If prev Is Nothing Then
            ws.Move Before:=ThisWorkbook.Worksheets(1)
        Else
            ws.Move After:=prev
        End If
        Set prev = ws
    Next s
End Sub

Private Sub EnsureTables()
    Dim s As Variant, ws As Worksheet, cols As Collection, tbl As ListObject, c As Variant
    Dim hdr() As Variant, j As Long, n As Long, lc As ListColumn, added As Long

    For Each s In mSheets
        If Len(s(1)) > 0 Then
            Set ws = GetSheet(CStr(s(0)))
            If Not mCols.Exists(CStr(s(1))) Then
                Fail "Keine Spalten fuer Tabelle " & s(1)
                GoTo NextSheet
            End If
            Set cols = mCols(CStr(s(1)))
            Set tbl = GetTableOnSheet(ws, CStr(s(1)))

            If tbl Is Nothing Then
                If Application.WorksheetFunction.CountA(ws.Cells) > 0 Or ws.ListObjects.Count > 0 Then
                    Fail "Blatt " & ws.Name & " ist nicht leer, Tabelle " & s(1) & " wird nicht angelegt"
                    GoTo NextSheet
                End If
                n = cols.Count
                ReDim hdr(1 To 1, 1 To n)
                For j = 1 To n
                    hdr(1, j) = cols(j)(0)
                Next j
                ws.Range("A1").Resize(1, n).Value = hdr
                Set tbl = ws.ListObjects.Add(1, ws.Range("A1").Resize(1, n), , 1)   ' xlSrcRange, xlYes
                tbl.Name = CStr(s(1))
                tbl.TableStyle = TABLE_STYLE
                RemoveEmptyRows tbl
                Info "Tabelle angelegt: " & s(1) & " (" & n & " Spalten)"
            Else
                added = 0
                For Each c In cols
                    If Not HasColumn(tbl, CStr(c(0))) Then
                        Set lc = tbl.ListColumns.Add
                        lc.Name = CStr(c(0))
                        added = added + 1
                        Info "Spalte ergaenzt: " & s(1) & "." & c(0)
                    End If
                Next c
                For Each lc In tbl.ListColumns
                    If Not SchemaHasColumn(cols, lc.Name) Then
                        Warn "Spalte " & s(1) & "." & lc.Name & " ist nicht im Schema (bleibt erhalten)"
                    End If
                Next lc
                If added = 0 Then Info "Tabelle vorhanden: " & s(1) & " (" & tbl.ListRows.Count & " Zeilen)"
            End If

            ' Zahlenformate je Spaltentyp (ganze Blattspalte, damit neue Zeilen es uebernehmen)
            For Each c In cols
                ws.Columns(tbl.ListColumns(CStr(c(0))).Range.Column).NumberFormat = TypeFormat(CStr(c(1)))
            Next c
            tbl.HeaderRowRange.Font.Bold = True
            ws.Rows(1).NumberFormat = "@"
            tbl.Range.Columns.AutoFit
            LimitColumnWidths ws, tbl
        End If
NextSheet:
    Next s
End Sub

Private Sub LoadSeeds()
    Dim seeds As Collection, sh As Variant, i As Long

    Set seeds = ReadCsv(mRepo & "\schema\seeds.csv")
    sh = seeds(1)
    For i = 2 To seeds.Count
        LoadSeedFile Fld(seeds(i), sh, "DATEI"), Fld(seeds(i), sh, "TABELLE"), UCase$(Fld(seeds(i), sh, "MODUS"))
    Next i
End Sub

' modus: EINFUEGEN (Standard) = nur fehlende Schluessel einfuegen, vorhandene Zeilen bleiben (Admin-Aenderungen);
'        ERSETZEN = Tabelleninhalt vollstaendig durch die Vorbelegung ersetzen (Repository ist fuehrend).
Private Sub LoadSeedFile(ByVal relPath As String, ByVal tableName As String, ByVal modus As String)
    Dim tbl As ListObject, rows As Collection, hdr As Variant, r As Variant
    Dim cols As Collection, keyCols As Collection, c As Variant, existing As Object
    Dim data As Variant, i As Long, j As Long, k As String, typ As String, colTyp As String
    Dim batch As Collection, rowArr() As Variant, nCols As Long, idx As Long, skipped As Long

    Set tbl = FindTable(tableName)
    If tbl Is Nothing Then
        Fail "Vorbelegung: Tabelle " & tableName & " nicht gefunden"
        Exit Sub
    End If
    Set rows = ReadCsv(mRepo & "\schema\" & Replace(relPath, "/", "\"))
    hdr = rows(1)
    Set cols = mCols(tableName)
    If modus = "ERSETZEN" And tbl.ListRows.Count > 0 Then
        tbl.DataBodyRange.Delete Shift:=xlShiftUp
        Info "Vorbelegung " & tableName & ": Inhalt wird ersetzt"
    End If
    Set keyCols = New Collection
    For Each c In cols
        If c(2) = "1" Then keyCols.Add CStr(c(0))
    Next c

    ' vorhandene Schluessel
    Set existing = CreateObject("Scripting.Dictionary")
    existing.CompareMode = vbTextCompare
    data = TableData(tbl)
    If Not IsEmpty(data) Then
        For i = 1 To UBound(data, 1)
            k = ""
            For Each c In keyCols
                k = k & "|" & KeyStr(data(i, ColIdx(tbl, CStr(c))))
            Next c
            existing(k) = True
        Next i
    End If

    nCols = tbl.ListColumns.Count
    Set batch = New Collection
    For i = 2 To rows.Count
        r = rows(i)
        k = ""
        For Each c In keyCols
            k = k & "|" & KeyStr(ConvertValue(Fld(r, hdr, CStr(c)), ColumnType(cols, CStr(c)), False))
        Next c
        If existing.Exists(k) Then
            skipped = skipped + 1
        Else
            ReDim rowArr(1 To nCols)
            For j = LBound(hdr) To UBound(hdr)
                idx = ColIdx(tbl, CStr(hdr(j)))
                colTyp = ColumnType(cols, CStr(hdr(j)))
                typ = colTyp
                If typ = "WERT" Then typ = MapConfigType(Fld(r, hdr, "TYP"))
                rowArr(idx) = ConvertValue(Fld(r, hdr, CStr(hdr(j))), typ, colTyp = "WERT")
            Next j
            SetIfColumn tbl, rowArr, "ANGELEGT_AM", Now
            SetIfColumn tbl, rowArr, "ANGELEGT_VON", "BUILD"
            If HasColumn(tbl, "AKTIV") Then
                If IsEmpty(rowArr(ColIdx(tbl, "AKTIV"))) Then rowArr(ColIdx(tbl, "AKTIV")) = True
            End If
            batch.Add rowArr
            existing(k) = True
        End If
    Next i

    If batch.Count > 0 Then AppendBatch tbl, batch
    Info "Vorbelegung " & tableName & ": " & batch.Count & " neu, " & skipped & " bereits vorhanden"
End Sub

Private Sub SetSchemaVersion()
    Dim tbl As ListObject, data As Variant, i As Long, ver As Long, found As Boolean
    Dim cK As Long, cW As Long

    ver = CLng(Val(Trim$(Replace(Replace(ReadText(mRepo & "\schema\schema_version.txt"), vbCr, ""), vbLf, ""))))
    Set tbl = FindTable("tbl_Config")
    If tbl Is Nothing Then Exit Sub
    cK = ColIdx(tbl, "SCHLUESSEL")
    cW = ColIdx(tbl, "WERT")
    data = TableData(tbl)
    If Not IsEmpty(data) Then
        For i = 1 To UBound(data, 1)
            If CStr(data(i, cK)) = "SCHEMA_VERSION" Then
                tbl.DataBodyRange.Cells(i, cW).Value = ver
                found = True
            End If
        Next i
    End If
    If found Then
        Info "SCHEMA_VERSION = " & ver
    Else
        Fail "SCHEMA_VERSION fehlt in tbl_Config"
    End If
End Sub

Private Sub CleanupSheets()
    Dim ws As Worksheet, i As Long, known As Boolean, s As Variant

    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set ws = ThisWorkbook.Worksheets(i)
        known = False
        For Each s In mSheets
            If StrComp(CStr(s(0)), ws.Name, vbTextCompare) = 0 Then known = True
        Next s
        If Not known Then
            If Application.WorksheetFunction.CountA(ws.Cells) = 0 And ws.ListObjects.Count = 0 _
               And ws.Shapes.Count = 0 And ThisWorkbook.Worksheets.Count > 1 Then
                Info "leeres Blatt entfernt: " & ws.Name
                ws.Delete
            Else
                Warn "Blatt " & ws.Name & " ist nicht im Schema und nicht leer (bleibt erhalten)"
            End If
        End If
    Next i
End Sub

Private Sub RunAfterBuild()
    Dim res As Variant, lines As Variant, i As Long
    On Error GoTo EH
    res = Application.Run("'" & ThisWorkbook.Name & "'!modApp.App_AfterBuild")
    lines = Split(CStr(res), vbLf)
    For i = LBound(lines) To UBound(lines)
        If Len(lines(i)) > 0 Then
            If Left$(lines(i), 6) = "FEHLER" Then
                Fail "Selbsttest: " & lines(i)
            Else
                Info "Selbsttest: " & lines(i)
            End If
        End If
    Next i
    Exit Sub
EH:
    Fail "Selbsttest nicht ausfuehrbar (" & Err.Number & " - " & Err.Description & "). " & _
         "Vermutlich Kompilierfehler: im VBA-Editor Debuggen > Kompilieren von VBAProject ausfuehren " & _
         "und die Meldung samt markierter Zeile zurueckmelden."
End Sub

'==============================================================================
' Hilfsfunktionen Tabellen
'==============================================================================

Private Function GetSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            Set GetSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function GetTableOnSheet(ByVal ws As Worksheet, ByVal tableName As String) As ListObject
    Dim tbl As ListObject
    For Each tbl In ws.ListObjects
        If StrComp(tbl.Name, tableName, vbTextCompare) = 0 Then
            Set GetTableOnSheet = tbl
            Exit Function
        End If
    Next tbl
End Function

Private Function FindTable(ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        Set FindTable = GetTableOnSheet(ws, tableName)
        If Not FindTable Is Nothing Then Exit Function
    Next ws
End Function

Private Function HasColumn(ByVal tbl As ListObject, ByVal colName As String) As Boolean
    Dim lc As ListColumn
    For Each lc In tbl.ListColumns
        If StrComp(lc.Name, colName, vbTextCompare) = 0 Then
            HasColumn = True
            Exit Function
        End If
    Next lc
End Function

Private Function ColIdx(ByVal tbl As ListObject, ByVal colName As String) As Long
    Dim i As Long
    For i = 1 To tbl.ListColumns.Count
        If StrComp(tbl.ListColumns(i).Name, colName, vbTextCompare) = 0 Then
            ColIdx = i
            Exit Function
        End If
    Next i
    Err.Raise vbObjectError + 900, "modBootstrap", "Spalte " & colName & " fehlt in " & tbl.Name
End Function

Private Function SchemaHasColumn(ByVal cols As Collection, ByVal colName As String) As Boolean
    Dim c As Variant
    For Each c In cols
        If StrComp(CStr(c(0)), colName, vbTextCompare) = 0 Then
            SchemaHasColumn = True
            Exit Function
        End If
    Next c
End Function

Private Function ColumnType(ByVal cols As Collection, ByVal colName As String) As String
    Dim c As Variant
    For Each c In cols
        If StrComp(CStr(c(0)), colName, vbTextCompare) = 0 Then
            ColumnType = CStr(c(1))
            Exit Function
        End If
    Next c
    ColumnType = "TEXT"
End Function

Private Function TableData(ByVal tbl As ListObject) As Variant
    Dim v As Variant, a() As Variant
    If tbl.ListRows.Count = 0 Then
        TableData = Empty
        Exit Function
    End If
    v = tbl.DataBodyRange.Value
    If IsArray(v) Then
        TableData = v
    Else
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        TableData = a
    End If
End Function

' Entfernt leere Datenzeilen (beim Anlegen erzeugt Excel ggf. eine leere Zeile).
Private Sub RemoveEmptyRows(ByVal tbl As ListObject)
    Dim i As Long
    For i = tbl.ListRows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(tbl.ListRows(i).Range) = 0 Then tbl.ListRows(i).Delete
    Next i
End Sub

Private Sub AppendBatch(ByVal tbl As ListObject, ByVal batch As Collection)
    Dim a() As Variant, i As Long, j As Long, n As Long, m As Long, total As Long, r As Variant
    n = batch.Count
    m = tbl.ListColumns.Count
    ReDim a(1 To n, 1 To m)
    For i = 1 To n
        r = batch(i)
        For j = 1 To m
            a(i, j) = r(j)
        Next j
    Next i
    total = tbl.ListRows.Count + n
    tbl.Parent.Cells(tbl.HeaderRowRange.Row + tbl.ListRows.Count + 1, tbl.Range.Column).Resize(n, m).Value = a
    tbl.Resize tbl.HeaderRowRange.Resize(1 + total)
End Sub

Private Sub SetIfColumn(ByVal tbl As ListObject, ByRef rowArr() As Variant, ByVal colName As String, ByVal v As Variant)
    If HasColumn(tbl, colName) Then rowArr(ColIdx(tbl, colName)) = v
End Sub

Private Sub LimitColumnWidths(ByVal ws As Worksheet, ByVal tbl As ListObject)
    Dim lc As ListColumn
    For Each lc In tbl.ListColumns
        If lc.Range.ColumnWidth > 60 Then lc.Range.ColumnWidth = 60
        If lc.Range.ColumnWidth < 8 Then lc.Range.ColumnWidth = 8
    Next lc
End Sub

Private Function TypeFormat(ByVal typ As String) As String
    Select Case UCase$(typ)
        Case "TEXT": TypeFormat = "@"
        Case "DATUM": TypeFormat = "dd.mm.yyyy"
        Case "DATUMZEIT": TypeFormat = "dd.mm.yyyy hh:mm:ss"
        Case "ZAHL": TypeFormat = "#,##0.00"
        Case "GANZZAHL": TypeFormat = "0"
        Case "PROZENT": TypeFormat = "0.0%"
        Case Else: TypeFormat = "General"
    End Select
End Function

Private Function MapConfigType(ByVal cfgTyp As String) As String
    Select Case UCase$(cfgTyp)
        Case "NUM": MapConfigType = "ZAHL"
        Case "BOOL": MapConfigType = "BOOL"
        Case "DATUM": MapConfigType = "DATUM"
        Case Else: MapConfigType = "TEXT"
    End Select
End Function

' Wandelt einen CSV-Wert (Zahlen mit Punkt, BOOL als TRUE/FALSE, Datum JJJJ-MM-TT) um.
Private Function ConvertValue(ByVal v As String, ByVal typ As String, ByVal generalCell As Boolean) As Variant
    If Len(v) = 0 Then
        ConvertValue = Empty
        Exit Function
    End If
    Select Case UCase$(typ)
        Case "ZAHL", "PROZENT": ConvertValue = Val(v)
        Case "GANZZAHL": ConvertValue = CLng(Val(v))
        Case "BOOL": ConvertValue = (UCase$(v) = "TRUE")
        Case "DATUM", "DATUMZEIT"
            ConvertValue = DateSerial(CInt(Left$(v, 4)), CInt(Mid$(v, 6, 2)), CInt(Mid$(v, 9, 2)))
        Case Else
            ' In Zellen ohne Textformat wuerde Excel "30" in eine Zahl umwandeln
            If generalCell Then
                ConvertValue = "'" & v
            Else
                ConvertValue = v
            End If
    End Select
End Function

Private Function KeyStr(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        KeyStr = ""
    ElseIf VarType(v) = vbDate Then
        KeyStr = Format$(v, "yyyy-mm-dd")
    ElseIf VarType(v) = vbBoolean Then
        KeyStr = IIf(v, "TRUE", "FALSE")
    ElseIf VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbCurrency Then
        KeyStr = Trim$(Str$(v))
    Else
        KeyStr = CStr(v)
    End If
End Function

'==============================================================================
' Hilfsfunktionen Dateien und CSV
'==============================================================================

' Liest eine Textdatei als UTF-8 (ASCII ist eine Teilmenge davon).
Private Function ReadText(ByVal path As String) As String
    Dim st As Object, s As String
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2          ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    s = st.ReadText(-1)  ' adReadAll
    st.Close
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
    End If
    ReadText = s
End Function

' Liest eine CSV (Trennzeichen ;) - Kommentarzeilen (#) und Leerzeilen werden uebersprungen.
' Ergebnis: Collection von 0-basierten String-Arrays, Element 1 = Kopfzeile.
Private Function ReadCsv(ByVal path As String) As Collection
    Dim lines As Variant, i As Long, l As String, res As Collection
    If Len(Dir$(path)) = 0 Then Err.Raise vbObjectError + 901, "modBootstrap", "Datei fehlt: " & path
    lines = Split(Replace(ReadText(path), vbCr, ""), vbLf)
    Set res = New Collection
    For i = LBound(lines) To UBound(lines)
        l = lines(i)
        If Len(Trim$(l)) > 0 And Left$(LTrim$(l), 1) <> "#" Then res.Add SplitCsvLine(l)
    Next i
    If res.Count = 0 Then Err.Raise vbObjectError + 902, "modBootstrap", "Datei leer: " & path
    Set ReadCsv = res
End Function

Private Function SplitCsvLine(ByVal line As String) As Variant
    Dim res() As String, n As Long, i As Long, ch As String, cur As String, inQ As Boolean
    ReDim res(0 To 0)
    i = 1
    Do While i <= Len(line)
        ch = Mid$(line, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(line, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" Then
            inQ = True
        ElseIf ch = ";" Then
            ReDim Preserve res(0 To n)
            res(n) = cur
            n = n + 1
            cur = ""
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    ReDim Preserve res(0 To n)
    res(n) = cur
    SplitCsvLine = res
End Function

' Feldwert einer CSV-Zeile ueber den Spaltennamen der Kopfzeile.
Private Function Fld(ByVal r As Variant, ByVal hdr As Variant, ByVal colName As String) As String
    Dim j As Long
    For j = LBound(hdr) To UBound(hdr)
        If StrComp(hdr(j), colName, vbTextCompare) = 0 Then
            If j <= UBound(r) Then Fld = r(j)
            Exit Function
        End If
    Next j
End Function

Private Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = ((GetAttr(path) And vbDirectory) = vbDirectory)
    Err.Clear
End Function

Private Sub EnsureFolder(ByVal path As String)
    If Len(path) = 0 Or FolderExists(path) Then Exit Sub
    EnsureFolder ParentFolder(path)
    MkDir path
End Sub

Private Function ParentFolder(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p > 3 Then ParentFolder = Left$(path, p - 1)
End Function

Private Function FolderName(ByVal path As String) As String
    FolderName = Mid$(path, InStrRev(path, "\") + 1)
End Function

Private Sub ExportFormCode(ByVal comp As Object, ByVal target As String)
    Dim f As Integer, cm As Object, code As String
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then code = cm.Lines(1, cm.CountOfLines)
    EnsureFolder ParentFolder(target)
    f = FreeFile
    Open target For Output As #f
    Print #f, "Attribute VB_Name = """ & comp.Name & """"
    Print #f, code
    Close #f
End Sub

Private Sub ExportWorkbookModule(ByVal comp As Object, ByVal target As String)
    Dim f As Integer, cm As Object, code As String
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then code = cm.Lines(1, cm.CountOfLines)
    EnsureFolder ParentFolder(target)
    f = FreeFile
    Open target For Output As #f
    Print #f, "VERSION 1.0 CLASS"
    Print #f, "BEGIN"
    Print #f, "  MultiUse = -1  'True"
    Print #f, "END"
    Print #f, "Attribute VB_Name = ""ThisWorkbook"""
    Print #f, "Attribute VB_GlobalNameSpace = False"
    Print #f, "Attribute VB_Creatable = False"
    Print #f, "Attribute VB_PredeclaredId = True"
    Print #f, "Attribute VB_Exposed = True"
    Print #f, code
    Close #f
End Sub

'==============================================================================
' Repository-Pfad, Zugriffspruefung, Protokoll
'==============================================================================

' Vergleicht BOOT_VERSION mit der Datei build\modBootstrap.bas im Repository.
Private Function BootstrapIsCurrent() As Boolean
    Dim txt As String, p As Long, q As Long, repoVer As Long
    Const MARK As String = "Private Const BOOT_VERSION As Long = "
    BootstrapIsCurrent = True
    If Len(Dir$(mRepo & "\build\modBootstrap.bas")) = 0 Then Exit Function
    txt = ReadText(mRepo & "\build\modBootstrap.bas")
    p = InStr(1, txt, MARK)
    If p = 0 Then Exit Function
    q = InStr(p, txt, vbLf)
    If q = 0 Then q = Len(txt) + 1
    repoVer = CLng(Val(Mid$(txt, p + Len(MARK), q - p - Len(MARK))))
    If repoVer > BOOT_VERSION Then
        MsgBox "Das Build-Modul in dieser Datei ist veraltet (Version " & BOOT_VERSION & _
               ", im Repository Version " & repoVer & ")." & vbLf & vbLf & _
               "Bitte im VBA-Editor (Alt+F11) modBootstrap entfernen (Export: Nein) und " & _
               "build\modBootstrap.bas neu importieren. Danach Build_Run erneut starten.", _
               vbExclamation, "Build"
        BootstrapIsCurrent = False
    End If
End Function

Private Function CheckVbaAccess() As Boolean
    Dim n As Long
    On Error Resume Next
    n = ThisWorkbook.VBProject.VBComponents.Count
    If Err.Number <> 0 Then
        MsgBox "Kein Zugriff auf das VBA-Projekt." & vbLf & vbLf & _
               "Datei > Optionen > Trust Center > Einstellungen fuer das Trust Center > " & _
               "Makroeinstellungen > 'Zugriff auf das VBA-Projektobjektmodell vertrauen' aktivieren " & _
               "und Excel neu starten.", vbExclamation, "Build"
        CheckVbaAccess = False
    Else
        CheckVbaAccess = True
    End If
    Err.Clear
End Function

Private Function AskRepoPath() As String
    Dim fd As Object, initial As String, p As String

    initial = StoredRepoPath()
    Set fd = Application.FileDialog(4)   ' msoFileDialogFolderPicker
    fd.Title = "Repository-Ordner 'vertragsmonitor' waehlen (enthaelt schema, src, build)"
    If Len(initial) > 0 Then fd.InitialFileName = initial & "\"
    If fd.Show <> -1 Then Exit Function
    p = fd.SelectedItems(1)
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)

    If Len(Dir$(p & "\schema\columns.csv")) = 0 Then
        MsgBox "Im gewaehlten Ordner fehlt schema\columns.csv." & vbLf & _
               "Bitte den obersten Ordner des Repositorys waehlen.", vbExclamation, "Build"
        Exit Function
    End If
    ThisWorkbook.Names.Add Name:=REPO_NAME_KEY, RefersTo:="=""" & Replace(p, """", """""") & """", Visible:=False
    AskRepoPath = p
End Function

Private Function StoredRepoPath() As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(REPO_NAME_KEY).RefersTo
    If Len(s) > 3 Then StoredRepoPath = Replace(Mid$(s, 3, Len(s) - 3), """""", """")
    Err.Clear
End Function

Private Sub Info(ByVal msg As String)
    AddLog "INFO  " & msg
End Sub

Private Sub Warn(ByVal msg As String)
    mWarn = mWarn + 1
    AddLog "WARN  " & msg
End Sub

Private Sub Fail(ByVal msg As String)
    mErr = mErr + 1
    AddLog "FEHLER " & msg
End Sub

Private Sub AddLog(ByVal line As String)
    If mLog Is Nothing Then Set mLog = New Collection
    mLog.Add line
    Debug.Print line
End Sub

' Schreibt das Protokoll nach <Repo>\tests\results\build_JJJJMMTT_HHMMSS.txt
Private Function WriteReport() As String
    Dim folder As String, path As String, f As Integer, l As Variant
    On Error GoTo EH
    folder = mRepo & "\tests\results"
    EnsureFolder folder
    path = folder & "\build_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    f = FreeFile
    Open path For Output As #f
    For Each l In mLog
        Print #f, l
    Next l
    Close #f
    WriteReport = path
    Exit Function
EH:
    WriteReport = ""
End Function
