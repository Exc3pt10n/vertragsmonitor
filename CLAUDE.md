# CLAUDE.md – Regeln für die Entwicklung des Vertragsmonitors

Das fachliche und technische Konzept liegt in `docs/` (Index im `README.md`). Es ist verbindlich;
Abweichungen werden im Konzept nachgezogen, nicht nur im Code.

## Grundsätzliches
- Zielplattform: Excel 365 für **Windows**, VBA. POC lokal, später SharePoint (Phase 10). Keine Add-ins, keine Drittsoftware.
- Claude Code kann Excel/VBA **nicht ausführen**. Alles Prüfbare wird in Python geprüft
  (`tools/`), VBA-Tests führt der Entwickler unter Windows aus und legt die Protokolle in
  `tests/results/` ab. Jede Änderung endet mit einer kurzen Anleitung, was unter Windows zu testen ist.
- Schema-Quelle: `schema/sheets.csv` (Blätter, Tabellen), `schema/columns.csv` (Spalten),
  `schema/seeds.csv` + `schema/seeds/*.csv` (Vorbelegungen), `schema/schema_version.txt`.
  `src/modules/modSchema.bas` wird mit `python3 tools/gen_modschema.py` erzeugt, nie von Hand editiert.
  Strukturänderung = CSV anpassen, `schema_version.txt` erhöhen, modSchema neu erzeugen.
- Build: `build/modBootstrap.bas` (Anleitung `build/ANLEITUNG.md`) erzeugt die Arbeitsmappe aus dem Repo.
  Das Bootstrap-Modul ist bewusst eigenständig und darf keine anderen Module referenzieren.
  Es kann sich nicht selbst ersetzen: Bei jeder Änderung `BOOT_VERSION` erhöhen und dem Anwender sagen,
  dass `modBootstrap` neu importiert werden muss.

## VBA-Konventionen
- `Option Explicit` in jedem Modul. Keine `Select`/`Activate`/`ActiveSheet`-Logik.
- Quelltext **nur ASCII**. Benutzertexte mit Umlauten über `T("schluessel")` aus `schema/seeds/texte.csv`.
- Dateien `.bas`/`.cls` werden mit CRLF-Zeilenenden **im Repository** gespeichert (`.gitattributes`: `-text`), damit sie direkt importierbar sind; Klassen mit korrektem `VERSION 1.0 CLASS`-Header und
  `Attribute VB_Name`.
- Tabellen-/Spaltennamen nur über Konstanten aus `modSchema`.
- Datenzugriff nur über `clsTable`/Repositories (ab Phase 2; Infrastruktur nutzt `modData`), immer arraybasiert.
  Tabellen auf geschützten Blättern lassen sich auch mit `UserInterfaceOnly` nicht erweitern – schreibende
  Funktionen heben den Blattschutz kurz auf (siehe `modData`); Formulare enthalten keine
  Fachlogik und greifen nie direkt auf Blätter zu.
- **Keine Array-Elemente direkt an `ParamArray`-Parameter übergeben** (z. B. `T("X", e(0))`): 64-Bit-VBA übergibt
  dann eine Speicheradresse statt des Werts (Windows-Test 01.12.2026). Wert vorher in eine Variable legen oder
  umwandeln (`CStr(e(0))`). Neue Prozeduren möglichst mit `Optional ByVal`-Parametern statt `ParamArray`.
  `lint_vba.py` meldet solche Aufrufe.
- **Keine Variablen/Parameter mit dem Namen einer VBA-Funktion** (auch nicht in anderer Schreibweise, z. B. `mId`
  verdeckt `Mid$` → „Erwartet: Datenfeld“, Windows-Test 01.12.2026). `lint_vba.py` prüft eine Liste solcher Namen.
- **Performance:** In Schleifen über Verträge oder Buchungen keine `Scripting.Dictionary` je Element anlegen
  (`CreateObject` ≈ 0,3 ms); Zeilen als Arrays mit fester Feldreihenfolge, Summen vorab gruppieren.
  Datensätze in Massenverarbeitung sind `clsRow` (`clsTable.RowObjects`, Ergebniszeilen, Importzeilen): Zugriff
  immer über `.Item(...)` (kein Standardmember), Schreiben nur auf Felder des Index; Hilfs-Dictionaries je Durchgang
  einmal anlegen und mit `RemoveAll` wiederverwenden.
  `Test_Performance` (1.500 Verträge / 150.000 Buchungen) muss unter 30 s bleiben.
- Late Binding für `Scripting.Dictionary`, `ADODB.Stream`, `VBIDE` usw.; keine zusätzlichen Verweise.
- Jede öffentliche Einstiegsprozedur hat `On Error GoTo EH` und stellt im Fehlerpfad über
  `modApp.EndBulk` ScreenUpdating/Calculation/Events/AutoSave wieder her.
- Namenspräfixe: `mod` Standardmodul, `cls` Klasse, `I` Interface, `frm` Formular, `tbl_` Tabelle;
  Blätter `UI_`, `DB_`, `L_`, `D_`, `R_`, `S_`, `X_`.

## Formulare (UserForms)
- Layout in `schema/forms/<frmName>.csv` (Format im Kopf von `frmAuswahl.csv`), Code in `src/forms/<frmName>.bas`.
  Der Build erzeugt bzw. leert und befüllt die Formulare über den VBA-Designer; `.frm/.frx` gibt es nicht.
- Beschriftungen mit Umlauten stehen in der Formular-CSV (UTF-8); Meldungen im Code über `T()`.
- Formulare enthalten nur UI-Logik; Speichern über Fachmodule (`modProjekt` …) und `modMaint`
  (Audit, Änderungsprotokoll, Feldhoheit). Öffnen immer als neue Instanz: `Set f = New frmX: f.OpenFor …: Unload f`.
- `check_schema.py` prüft die Formular-CSVs und dass im Code nur vorhandene Steuerelemente verwendet werden.

## Tests
- VBA-Tests liegen in `tests/vba/` (`modTestRunner` + `modTest_*.bas`) und werden vom Build mit importiert.
  Neue Testmodule in `modTestRunner.RunSuite` eintragen. Tests arbeiten nur auf der temporären Tabelle
  `tblXTest` (Blatt `X_Test`), nie auf echten Daten.
- Erwartete Werte kommen aus Python-Referenzen (`tools/reference_*.py` → `tests/golden/`), Testdateien
  aus `tools/gen_testdata.py` (→ `tests/data/`). Spezifikation zuerst in Python, dann VBA.

## Prüfungen vor jedem Commit
- `python3 tools/normalize_vba.py` (CRLF setzen, nach dem Schreiben von VBA-Dateien)
- `python3 tools/check_all.py` (modSchema aktuell, Schema-Konsistenz, VBA-Lint inkl. Namenskollisionen,
  Kalender-Golden-Files aktuell)
- `python3 tools/reference_calc.py --check` (ab Phase 5/6)
