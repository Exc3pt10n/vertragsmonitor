# CLAUDE.md – Regeln für die Entwicklung des Vertragsmonitors

Das fachliche und technische Konzept liegt in `docs/` (Index im `README.md`). Es ist verbindlich;
Abweichungen werden im Konzept nachgezogen, nicht nur im Code.

## Grundsätzliches
- Zielplattform: Excel 365 für **Windows**, VBA, Datei auf SharePoint. Keine Add-ins, keine Drittsoftware.
- Claude Code kann Excel/VBA **nicht ausführen**. Alles Prüfbare wird in Python geprüft
  (`tools/`), VBA-Tests führt der Entwickler unter Windows aus und legt die Protokolle in
  `tests/results/` ab. Jede Änderung endet mit einer kurzen Anleitung, was unter Windows zu testen ist.
- Schema-Quelle ist `schema/tables.csv`; `modSchema.bas` wird daraus generiert, nie von Hand editiert.

## VBA-Konventionen
- `Option Explicit` in jedem Modul. Keine `Select`/`Activate`/`ActiveSheet`-Logik.
- Quelltext **nur ASCII**. Benutzertexte mit Umlauten über `T("schluessel")` aus `schema/texte.csv`.
- Dateien `.bas`/`.cls` werden mit CRLF-Zeilenenden **im Repository** gespeichert (`.gitattributes`: `-text`), damit sie direkt importierbar sind; Klassen mit korrektem `VERSION 1.0 CLASS`-Header und
  `Attribute VB_Name`.
- Tabellen-/Spaltennamen nur über Konstanten aus `modSchema`.
- Datenzugriff nur über `clsTable`/Repositories, immer arraybasiert; Formulare enthalten keine
  Fachlogik und greifen nie direkt auf Blätter zu.
- Late Binding für `Scripting.Dictionary`, `ADODB.Stream`, `VBIDE` usw.; keine zusätzlichen Verweise.
- Jede öffentliche Einstiegsprozedur hat `On Error GoTo EH` und stellt im Fehlerpfad über
  `modApp.EndBulk` ScreenUpdating/Calculation/Events/AutoSave wieder her.
- Namenspräfixe: `mod` Standardmodul, `cls` Klasse, `I` Interface, `frm` Formular, `tbl_` Tabelle;
  Blätter `UI_`, `DB_`, `L_`, `D_`, `R_`, `S_`, `X_`.

## Prüfungen vor jedem Commit
- `python3 tools/check_schema.py`
- `python3 tools/lint_vba.py`
- `python3 tools/reference_calc.py --check` (sobald vorhanden)
