Attribute VB_Name = "modTest_Forms"
'==============================================================================
' Tests fuer die vom Masken-Generator erzeugten Formulare (ohne sie anzuzeigen)
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim fa As frmAuswahl, fp As frmProjekt

    CaseName "frmAuswahl erzeugt"
    Set fa = New frmAuswahl
    AssertTrue HasControl(fa, "lstItems"), "lstItems"
    AssertTrue HasControl(fa, "txtFilter"), "txtFilter"
    AssertTrue HasControl(fa, "cmdOk"), "cmdOk"
    AssertEqual "Abbrechen", fa.Controls("cmdCancel").Caption, "Beschriftung aus Formularbeschreibung"
    AssertTrue fa.Controls("cmdCancel").Cancel, "Eigenschaft Cancel gesetzt"
    Unload fa

    CaseName "frmProjekt erzeugt"
    Set fp = New frmProjekt
    AssertTrue HasControl(fp, "fraKont"), "Rahmen fraKont"
    AssertTrue HasControl(fp, "lstKont"), "Liste im Rahmen"
    AssertTrue fp.Controls("lstKont").Parent.Name = "fraKont", "lstKont liegt im Rahmen"
    AssertEqual 3, fp.Controls("lstKont").ColumnCount, "ColumnCount aus Eigenschaften"
    AssertEqual 2, fp.Controls("cboStatus").Style, "Style=2 (nur Auswahl)"
    AssertEqual 40, fp.Controls("txtId").MaxLength, "MaxLength"
    AssertEqual "Hinzuf" & ChrW$(&HFC) & "gen", fp.Controls("cmdKontAdd").Caption, "Umlaut in Beschriftung"
    Unload fp

    Dim fm As frmMitarbeiter, fs As frmSuche
    CaseName "frmMitarbeiter erzeugt"
    Set fm = New frmMitarbeiter
    AssertTrue HasControl(fm, "optIntern") And HasControl(fm, "optExtern"), "Optionsfelder"
    AssertTrue HasControl(fm, "chkCats"), "Kontrollkaestchen"
    AssertTrue fm.Controls("txtBemerkung").MultiLine, "mehrzeilige Bemerkung"
    AssertTrue Not fm.Controls("txtId").Enabled, "ID nicht editierbar"
    Unload fm

    CaseName "frmSuche erzeugt"
    Set fs = New frmSuche
    AssertEqual 5, fs.Controls("lstErgebnis").ColumnCount, "5 Spalten (Typcode verborgen)"
    AssertTrue fs.Controls("chkMitarbeiter").Value, "Mitarbeiter vorausgewaehlt"
    AssertTrue Not fs.Controls("chkInaktive").Value, "inaktive nicht vorausgewaehlt"
    AssertTrue fs.Controls("cmdSuchen").Default, "Enter startet die Suche"
    AssertTrue HasControl(fs, "chkVertraege"), "Vertraege durchsuchbar"
    Unload fs

    Dim fval As frmVertrag
    CaseName "frmVertrag erzeugt"
    Set fval = New frmVertrag
    AssertEqual 5, fval.Controls("mpgVertrag").Pages.Count, "5 Seiten"
    AssertEqual "1 Stammdaten", fval.Controls("mpgVertrag").Pages(0).Caption, "Seite 1"
    AssertEqual "3 Budget und S" & ChrW$(&HE4) & "tze", fval.Controls("mpgVertrag").Pages(2).Caption, "Seite 3 mit Umlaut"
    AssertTrue HasControl(fval, "lstKond") And HasControl(fval, "lstZu") And HasControl(fval, "lstPruefung"), "Listen"
    AssertEqual "fraKond", fval.Controls("lstKond").Parent.Name, "Tagessatzliste im Rahmen"
    AssertEqual 6, fval.Controls("lstZu").ColumnCount, "Zuordnungsliste 6 Spalten"
    Unload fval
End Sub

Private Function HasControl(ByVal frm As Object, ByVal nm As String) As Boolean
    Dim c As Object
    On Error Resume Next
    Set c = frm.Controls(nm)
    HasControl = (Err.Number = 0 And Not c Is Nothing)
    Err.Clear
End Function
