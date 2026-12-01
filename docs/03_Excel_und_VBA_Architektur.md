# Teil C – Excel-Blattkonzept, VBA-Architektur, Objektmodell

Kapitel 6, 7 und 8.

---

## 6. Excel-Blattkonzept

### 6.1 Namenskonvention und Sichtbarkeit

| Präfix | Zweck | Sichtbarkeit | Schutz |
|---|---|---|---|
| `UI_` | Navigation/Start | sichtbar | geschützt, nur Buttons |
| `DB_` | Dashboards | sichtbar | geschützt; nur Auswahlzellen (Dropdown) entsperrt |
| `L_` | Listen zum Lesen/Filtern | sichtbar | **ungeschützt** (Sortieren erfordert sonst entsperrte Zellen); Listen sind Ansichten und werden nach jedem Speichern neu geschrieben |
| `D_` | Datentabellen (Stamm/Bewegung) | ausgeblendet (`xlSheetHidden`) | geschützt |
| `R_` | Ergebnistabellen (berechnet) | ausgeblendet | geschützt |
| `S_` | System/Konfiguration | `xlSheetVeryHidden` | geschützt |
| `X_` | Import-Staging (temporär) | `xlSheetVeryHidden` | – |

*Begründung `xlSheetHidden` für D_/R_:* Admins und Prüfer können sie über „Einblenden“ einsehen
(Transparenz, Prüfbarkeit); Formeln in Dashboards funktionieren unabhängig von der Sichtbarkeit.
`VeryHidden` nur für Systemblätter, deren direkte Änderung Schaden anrichtet.

Blattschutz mit `UserInterfaceOnly:=True` (bei jedem Öffnen neu gesetzt, da diese Einstellung nicht
gespeichert wird) – VBA darf schreiben, Benutzer nicht.
**Einschränkung:** Excel-Tabellen (ListObjects) lassen sich auf geschützten Blättern auch mit
`UserInterfaceOnly` nicht vergrößern. Schreibende Datenzugriffe heben den Schutz daher kurz auf
und setzen ihn sofort wieder (`modData`). Im Entwicklermodus (`DEV_MODUS`) sind alle Blätter sichtbar
und ungeschützt.

### 6.2 Blattübersicht

| Blatt | Inhalt |
|---|---|
| `UI_Start` | Startseite: Datenstand, letzter Import, Kurz-KPIs, Buttons (Import, Neu berechnen, Vertrag anlegen, Suche, Dashboards, Listen, Administration), Versionsinfo, Sperrhinweis |
| `DB_Management` | Management-Dashboard |
| `DB_Projekt` | Projekt-Dashboard (Auswahl per Dropdown) |
| `DB_Mitarbeiter` | Mitarbeiter-Dashboard |
| `DB_Vertrag` | Vertrags-Dashboard |
| `L_Vertraege` | Alle Verträge mit Kern-KPIs und Ampel |
| `L_Risiken` | Gelbe/rote/graue Verträge mit Begründung, sortiert nach Risiko-Score |
| `L_Auslauf` | Auslaufende Verträge und fällige Verlängerungsentscheidungen (30/60/90) |
| `L_Klaerung` | Nicht zugeordnete CATS-Stunden (verdichtet je Person/Kontierung/Monat) |
| `L_Massnahmen` | Offene Maßnahmen |
| `L_ImportHistorie` | Lesesicht auf `tbl_Import` |
| `D_*`, `R_*`, `S_*` | siehe Kap. 9 |

### 6.3 Dashboards ohne VBA lesbar

Alle `DB_`- und `L_`-Blätter beziehen ihre Daten über **Formeln** (`FILTER`, `SORTBY`, `XVERWEIS`,
`SUMMEWENNS`) aus `R_`-Tabellen. Auswahl (Projekt, MA, Vertrag) per **Datenüberprüfungs-Dropdown**.
Damit funktioniert das Ansehen und Umschalten **in Excel im Browser** und auf Rechnern ohne Makrofreigabe.

Für `L_`-Listen gibt es zwei Varianten; Entscheidung: **Variante B**.
- A: Spill-Formel (`=SORTBY(FILTER(...))`) → Autofilter auf Spill-Bereichen nicht möglich. ✗
- B: VBA schreibt die Liste nach jeder Berechnung als **ListObject mit Werten** → Autofilter, Sortieren,
  Kopieren funktionieren auch im Browser. ✔ (Listen sind nach jeder Berechnung aktuell, da sie Teil
  des Berechnungslaufs sind.)

---

## 7. Architektur der VBA-Lösung

### 7.1 Schichtenmodell

```
┌──────────────────────────────────────────────────────────────────┐
│ Präsentation   UserForms (frm*), Blatt-Ereignisse, Buttons        │
│                modNavigation, modUiHelper                         │
├──────────────────────────────────────────────────────────────────┤
│ Anwendung      Services: ImportService, CalcService,             │
│ (Use Cases)    ForecastService, RiskService, ListService,        │
│                MaintenanceService (CRUD inkl. Validierung, Audit)│
├──────────────────────────────────────────────────────────────────┤
│ Domäne         clsVertrag, clsMitarbeiter, clsProjekt,           │
│                clsKennzahl, clsForecastResult, clsAmpelResult,   │
│                IForecastMethod + Implementierungen                │
├──────────────────────────────────────────────────────────────────┤
│ Datenzugriff   clsTable (generisches ListObject-Repository),     │
│                clsRepository je Entität, clsUnitOfWork           │
├──────────────────────────────────────────────────────────────────┤
│ Infrastruktur  modConfig, modLog, modErr, modCalendar, modParse, │
│                modFile (Dialog, CSV/UTF-8), modApp (Performance- │
│                modus, Sperre, AutoSave), modSecurity (Rollen),   │
│                clsIdGenerator, modSchema / modBuild (Installer)  │
└──────────────────────────────────────────────────────────────────┘
```

**Regel:** Abhängigkeiten nur nach unten. Formulare greifen **nie** direkt auf Blätter zu, sondern
rufen Services. *Begründung:* Die einzige Stelle, an der Excel-Strukturen bekannt sind, ist die
Datenzugriffsschicht → Spaltenänderungen betreffen eine Stelle; Logik ist ohne UI testbar.

### 7.2 Zentrale technische Entscheidungen

| Thema | Entscheidung | Begründung |
|---|---|---|
| Datenzugriff | Gesamte Tabelle als `Variant`-Array lesen, im Speicher verarbeiten, in **einem** Schreibvorgang zurückschreiben | Faktor 100+ schneller als Zellzugriff; atomarer (weniger halbfertige Zustände) |
| Indizes | `Scripting.Dictionary` (Late Binding: `CreateObject`) für Schlüssel → Zeilenindex | O(1)-Zugriff; Late Binding vermeidet Verweisprobleme bei unterschiedlichen Office-Ständen |
| Verweise | Keine zusätzlichen VBA-Verweise außer Standard; alles Externe Late Bound | Keine „Fehlender Verweis“-Fehler auf fremden Rechnern |
| Fehlerbehandlung | Jede öffentliche Prozedur: `On Error GoTo EH`; zentraler Handler `modErr.Handle` → Log + Benutzermeldung; Services werfen mit `Err.Raise` eigene Fehlernummern (`vbObjectError + n`) | Konsistente Meldungen, Logprotokoll für Support |
| Transaktionsnähe | Import/Berechnung: (1) Sperre setzen, (2) AutoSave aus, (3) alles im Speicher berechnen, (4) erst bei Erfolg schreiben, (5) speichern, (6) AutoSave-Ausgangszustand wiederherstellen | Excel hat keine Transaktionen; „erst rechnen, dann schreiben“ minimiert inkonsistente Zustände |
| Performancemodus | `modApp.BeginBulk` / `EndBulk`: ScreenUpdating, Calculation manuell, EnableEvents aus – **immer** im Fehlerpfad zurückgesetzt | Klassischer VBA-Fehler: abgebrochenes Makro hinterlässt Excel im Handmodus |
| Konfiguration | Einmal pro Lauf in Dictionary laden (`modConfig.Get("KEY")`) | Keine verstreuten Konstanten; Admin-änderbar |
| Datumslogik | Eigenes `modCalendar` mit `Arbeitstage(von, bis)` auf Basis `tbl_Feiertag` (Faktoren) | `NETWORKDAYS` kennt keine halben Tage; eigene Funktion ist testbar |
| CSV-Lesen | `ADODB.Stream` (Late Bound) mit konfigurierbarem Zeichensatz, eigener Parser (Trennzeichen, Anführungszeichen) | `Workbooks.Open` für CSV interpretiert Datum/Dezimal nach Gebietsschema falsch und schneidet führende Nullen (PERNR!) ab |
| XLSX-Lesen | `Workbooks.Open(ReadOnly:=True, UpdateLinks:=0)` unsichtbar, `UsedRange.Value` ins Array, sofort schließen | Standardweg, kein Zusatztool |
| UI-Steuerung Rollen | `modSecurity.HasRole("PFLEGE")` blendet Buttons/Formularfunktionen | Bedienkomfort, keine Sicherheit (siehe Kap. 19) |
| Ereignisse | `Workbook_Open`: Version prüfen, Schutz mit UserInterfaceOnly setzen, Startblatt aktivieren, verwaiste Sperre melden | |
| Versionierung | `APP_VERSION` im Code (Konstante), `SCHEMA_VERSION` in `tbl_Config`; beim Öffnen Vergleich → Migrationshinweis | Update-Konzept V11 |

### 7.3 Ablauf „Neu berechnen“ (Orchestrierung)

```
CalcService.RunAll(datenstand)
 1. Sperre + Bulk-Modus
 2. Lade Config, Kalender, Schwellwerte
 3. Lade Verträge, Konditionen, Zuordnungen, Overrides → Domänenobjekte
 4. CATS-Zuordnung (Regelkaskade) über tbl_CATS → Array mit VERTRAG_ID/PT
 5. Verdichtung → tbl_CATS_Monat (komplett neu geschrieben)
 6. je Vertrag: Kennzahlen → Forecast → Ampel
 7. Aggregation MA / Projekt
 8. Schreiben: tbl_Kennzahl, tbl_Ampel_Detail, tbl_MA_Kennzahl, tbl_Projekt_Kennzahl
 9. Snapshot (ersetzen für Datenstand)
10. Listen L_* neu aufbauen
11. Log, Sperre lösen, Bulk-Modus aus, speichern
```

*Begründung „komplett neu rechnen“ statt inkrementell:* Bei ~1.500 Verträgen und ~20.000 Monatszeilen
dauert ein Vollaufbau Sekunden. Inkrementelle Logik wäre deutlich fehleranfälliger (Abhängigkeiten
über Konditionen, Zuordnungen, Overrides) – Einfachheit schlägt Optimierung.

### 7.4 Modulliste

| Modul | Art | Verantwortung |
|---|---|---|
| `modMain` | Std | Einstiegspunkte für Buttons (`Btn_Import`, `Btn_Recalc` …) |
| `modApp` | Std | Bulk-Modus, AutoSave, Sperre, Versionsprüfung |
| `modConfig` | Std | Konfigurationszugriff |
| `modErr` | Std | Fehlerbehandlung |
| `modLog` | Std | Logging |
| `modCalendar` | Std | Arbeitstage, Monatsgrenzen, Perioden |
| `modParse` | Std | Zahl/Datum/Text aus SAP-Formaten |
| `modFile` | Std | Dateidialog, CSV/XLSX lesen, Hash |
| `modSecurity` | Std | Benutzer/Rollen |
| `modSchema` | Std | Schemadefinition (Tabellen, Spalten, Typen, Formate) |
| `modBuild` | Std | Installer/Migration: Blätter/Tabellen aus Schema erzeugen und prüfen |
| `modNavigation` | Std | Blattwechsel, Doppelklick-Routing |
| `modTest` | Std | Testrunner + Tests (nicht in Produktivversion aktiv) |
| `clsTable` | Klasse | Generischer ListObject-Zugriff |
| `clsRepo*` | Klasse | Entitätsspezifische Repositories |
| `clsIdGenerator` | Klasse | Nummernkreise |
| `cls*Service` | Klasse | Anwendungslogik |
| Domänenklassen | Klasse | siehe Kap. 8 |

---

## 8. Objektmodell der VBA-Klassen

VBA kennt keine Vererbung, aber **Schnittstellen** (`Implements`). Diese werden gezielt dort eingesetzt,
wo Austauschbarkeit fachlich gewollt ist (Forecastmethoden, Ampelindikatoren, Importtypen).
Ansonsten einfache Klassen mit Properties – *Begründung:* Übermäßige Abstraktion macht VBA-Code für
spätere Wartende (oft Fachanwender mit VBA-Kenntnissen) unlesbar.

### 8.1 Datenzugriff

```
clsTable
  + Init(tableName As String)
  + Load()                              ' Array + Spaltenmap in Speicher
  + ColIndex(colName) As Long
  + RowCount As Long
  + Value(row, colName) As Variant
  + SetValue(row, colName, v)
  + FindRow(keyCol, keyValue) As Long   ' über Index-Dictionary
  + BuildIndex(keyCol)
  + AddRow() As Long                    ' im Speicher
  + DeleteRows(predicate-Liste)         ' im Speicher
  + Flush()                             ' einmaliges Zurückschreiben, Tabellengröße anpassen
  + Data As Variant                     ' direkter Arrayzugriff für Massenoperationen

clsRepoVertrag  (analog clsRepoMitarbeiter, clsRepoProjekt, clsRepoZuordnung, clsRepoKondition …)
  + GetById(id) As clsVertrag
  + GetAll(Optional nurAktive) As Collection
  + Save(v As clsVertrag, quelle)       ' Validierung, Audit-Spalten, Änderungsprotokoll
  + Exists(id) As Boolean
  + FindBySap(ebeln, ebelp) As clsVertrag
```

### 8.2 Domäne

```
clsMitarbeiter
  Id, Pernr, Nachname, Vorname, Art, OE, Kostenstelle, LieferantId,
  Eintritt, Austritt, Status, CatsRelevant
  + Anzeigename()
  + Validate() As Collection            ' Liste von Fehlermeldungen

clsVertrag
  Id, VertragsNr, Ebeln, Ebelp, Bezeichnung, ProjektId, Projektleiter, Verantwortlicher,
  LieferantId, Art, Status, StartDatum, EndDatum, VerlOption, VerlOptionBis, VerlBedarf,
  KuendFristTage, BeschaffVorlaufTage, AbrechEinheit, StdJePT, BudgetPT, BudgetEUR, MaxPT, MaxEUR
  Konditionen As Collection (clsKondition)
  Zuordnungen As Collection (clsZuordnung)
  Overrides   As Collection (clsForecastOverride)
  + TagessatzAm(d As Date) As Double
  + StdJePTEff() As Double              ' mit Default
  + EntscheidungsTermin() As Date
  + IstAktivAm(d As Date) As Boolean
  + Validate() As Collection

clsKondition       GueltigAb, GueltigBis, Tagessatz
clsZuordnung       MaId, GueltigAb, GueltigBis, KontingentPT, AuslastungPct
clsForecastOverride Art, Wert, GueltigBis, Begruendung

clsMonatsreihe                         ' Verbrauchsreihe eines Vertrags
  + Add(periode, pt, eur, arbeitstage)
  + PT(periode), EUR(periode), AT(periode)
  + Perioden() As Variant              ' sortiert
  + SummePT(vonPeriode, bisPeriode)
  + Rate(vonPeriode, bisPeriode)       ' PT je Arbeitstag
  + AnzahlAbgeschlosseneMonate(datenstand)

clsKennzahl                            ' Ergebnisobjekt, 1:1 zu Zeile tbl_Kennzahl
  (alle Felder aus 9.4)
  + ToRowArray() As Variant

clsForecastResult
  RateFC, FcPTEnde, FcEUREnde, FcPTMin, FcPTMax, ReichweiteDatum, Methode, Monatswerte (Collection)

clsAmpelResult
  Gesamt, Wert, Gruende As Collection, Details As Collection (clsIndikatorErgebnis)
  + Merge(einzel As clsIndikatorErgebnis)   ' schlechtester gewinnt
```

### 8.3 Austauschbare Strategien (Interfaces)

```
IForecastMethod
  + Name() As String
  + IsApplicable(ctx As clsForecastContext) As Boolean
  + Rate(ctx As clsForecastContext) As Double        ' PT je Arbeitstag

  Implementierungen:
  clsFcPlan          ' Budget linear (Fallback ohne Ist-Historie)
  clsFcRunRate       ' parametrisiert: 3M / 6M / Gesamt
  clsFcWeighted      ' gewichtete Kombination + Plan-Blending (Standard)
  clsFcOverride      ' manuelle Rate

clsForecastContext   ' alles, was eine Methode braucht – keine Blattzugriffe
  Vertrag, Reihe (clsMonatsreihe), Datenstand, Kalender-Referenz, Saisonfaktoren, Config

IRiskIndicator
  + Code() As String
  + Evaluate(k As clsKennzahl, v As clsVertrag, s As clsSchwellwert) As clsIndikatorErgebnis

  Implementierungen (je eine Klasse, siehe Kap. 14):
  clsIndLaufzeit, clsIndEntscheidung, clsIndBudgetPT, clsIndBudgetEUR, clsIndBurnIndex,
  clsIndForecast, clsIndUnterausschoepfung, clsIndReichweite, clsIndRestPT, clsIndDatenqualitaet,
  clsIndEinsatzdauer

ISapImporter
  + ImportTyp() As String
  + Read(path) As Variant                       ' Rohdaten
  + MapAndValidate(raw) As clsImportBatch       ' Staging + Fehler
  + Preview(batch) As clsImportPreview          ' neu/geändert/unverändert/fehlend
  + Commit(batch) As clsImportResult

  Implementierungen: clsImpVertrag, clsImpCats, clsImpMitarbeiter (V1.1)
```

*Begründung Interfaces genau hier:* Neue Indikatoren oder Forecastmethoden sind die wahrscheinlichsten
Erweiterungen. Mit Interface werden sie als neue Klasse ergänzt und in einer Registrierungsliste
eingetragen, ohne bestehenden Code zu verändern.

### 8.4 Services

```
clsImportService     + Run(typ)                     ' steuert Assistent-Schritte
clsMappingService    + AssignContract(catsRow…)     ' Regelkaskade (Kap. 12)
clsCalcService       + RunAll(datenstand)           ' Orchestrierung (7.3)
clsForecastService   + Compute(ctx) As clsForecastResult
clsRiskService       + Evaluate(k, v) As clsAmpelResult
clsListService       + RebuildAll()
clsMaintenanceService+ SaveMitarbeiter / SaveVertrag / … (Validierung, Audit, Änderungsprotokoll)
clsSearchService     + Search(text) As Collection   ' über MA, Verträge, Projekte, SAP-Nummern
```
