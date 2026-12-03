# Vertragsmonitor – Entwicklerhandbuch

Stand: Version 0.15. Verbindliche Regeln stehen in `CLAUDE.md`; das Konzept in `docs/` (Index im README).

## 1. Aufbau

| Schicht | Inhalt |
|---|---|
| Schema | `schema/*.csv` (Blätter, Spalten, Vorbelegungen, Texte, Masken-Layouts); `modSchema` wird erzeugt |
| Daten | `clsTable` (arraybasiert), `clsRow` (Zeile ohne Dictionary), `modData`, `modMaint` (Speichern mit Feldhoheit und Änderungsprotokoll) |
| Fachlogik | `modImport*`, `modCatsZuord`, `modKlaerung`, `modCalc`, `modAmpel`, `modFcOverride`, `modFreigabe`, `modVertrag`, `modProjekt`, `modMitarbeiter`, `modMassnahme`, `modVerlaengerung`, `modKonfiguration`, `modBenutzer` |
| Ausgabe | `modListen` (Wertelisten `L_*`), `modDashboard` (Formel-Dashboards `DB_*`) |
| Oberfläche | `frm*` (nur UI-Logik), `modUI` (Startseite, Schaltflächen), `modNavigation` (Doppelklick) |
| Betrieb | `modApp` (Bulk-Modus, Blattschutz, Start), `modSperre`, `modLog`, `modErr`, `modSecurity`, `modConfig`, `modText` |
| Build | `build/modBootstrap.bas` (eigenständig, `BOOT_VERSION`) |

## 2. Arbeitsweise

1. **Spezifikation in Python** (`tools/reference_*.py`) mit synthetischen Testdaten (`tools/testdata_*.py`,
   `tools/gen_testdata.py`) → Golden Files in `tests/golden/`.
2. **VBA umsetzen**; Tests in `tests/vba/modTest_*.bas` vergleichen gegen die Golden Files und werden in
   `modTestRunner.RunSuite` eingetragen.
3. **Vor jedem Commit:** `python3 tools/normalize_vba.py` und `python3 tools/check_all.py`
   (modSchema aktuell, Schema/Masken/Texte konsistent, VBA-Lint, alle Golden Files aktuell).
4. **Unter Windows:** `Build_Run`, Kompilieren, `Test_RunAll`, `Test_Handtest` (Handtest und Dashboard-Test auf
   einer Kopie der Mappe), `Test_Performance` (1.500 Verträge / 150.000 Buchungen, Grenze 30 s).

| Golden File | Referenz | VBA-Test |
|---|---|---|
| `calendar_*.csv` | `reference_calendar.py` | `modTest_Calendar` |
| `import_flm.csv` | `reference_import_flm.py` | `modTest_Import` |
| `cats_*.csv` | `reference_cats.py` | `modTest_Cats` |
| `calc_kennzahlen.csv` | `reference_calc.py` | `modTest_Calc` |
| `ampel.csv` | `reference_ampel.py` | `modTest_Ampel` |
| `listen.csv` | `reference_listen.py` | `modTest_Listen` |
| `dashboard.csv` | `reference_dashboard.py` | `modTest_Dashboard` (im Handtest-Lauf) |
| `saison.csv` | `reference_saison.py` | `modTest_Saison` |

## 3. Fallstricke (aus Windows-Tests)

- **64-Bit-ParamArray:** Array-Elemente nie direkt übergeben (`T("X", a(0))`) – erst in eine Variable.
- **Namen:** Keine Bezeichner wie VBA-Funktionen oder Schlüsselwörter (`mId`→`Mid$`, `Name`, `PV`, `Imp` …);
  Groß-/Kleinschreibung zählt nicht (`s`/`S` = Doppeldeklaration). `lint_vba.py` prüft das.
- **Performance:** kein `CreateObject("Scripting.Dictionary")` je Zeile; `clsRow` und Arrays verwenden.
- **clsRow** hat keinen Standardmember: immer `.Item(...)`.
- **Dashboard-Formeln:** `Range.Formula2` mit „=“; englische Funktionsnamen; XLOOKUP mit Array-Suchwerten liefert
  Werte (leer → 0), mit Einzelwert einen Bezug (leer → ""); Überlaufzellen übernehmen kein Zahlenformat;
  Shapes haben kein `PrintObject` (über `DrawingObject`).
- **Datenschutz:** echte SAP-Exporte nie ins Repository; Tests nur mit synthetischen Daten.

## 4. Offene Punkte

- Verdichtung alter CATS-Einzelbuchungen (`AUFBEWAHRUNG_MONATE_EINZEL`) – `WriteMonat` müsste Monate außerhalb
  der Einzelbuchungen erhalten.
- Masken `frmImportMapping` (Mapping wird im Repository gepflegt) und `frmFortschritt` (Statusleiste genügt) bewusst
  nicht umgesetzt.
- Pilot mit echten Daten (alle Klärungsfragen beantwortet: K3 Vertrag = Bestellposition, F4 eine Person je
  Position, K11 nur Einkaufsbudget, F5 FLM-Transaktion `ZFLM_PERSON`), Auslegungsregeln Kap. 14.5a/15.7, Performance mit echten Mengen.
- Phase 10: SharePoint (Makrofreigabe K7, Sperre und AutoSave im Mehrbenutzerbetrieb, Excel im Browser).
