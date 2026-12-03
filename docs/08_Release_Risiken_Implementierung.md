# Teil H – MVP, Roadmap, Risiken, Implementierungsplan

Kapitel 17–20.

---

## 17. MVP Version 1.0

### 17.1 Leitlinie
Das MVP beantwortet **alle 12 Managementfragen für externe Verträge** mit belastbaren Zahlen –
vor allem dort, wo Geld fließt und Fristen drohen. Komfort und Spezialfälle folgen in 1.x/2.0.
*Begründung:* Ein Tool, das nach 8 Wochen echte Risiken zeigt, bekommt Rückhalt; eines, das nach
6 Monaten „fast fertig“ ist, nicht. Gleichzeitig enthält das MVP alles, was **später nicht
nachholbar** ist (Snapshots, Importhistorie, Änderungsprotokoll).

### 17.2 Umfang

| Bereich | Im MVP 1.0 | Nicht im MVP |
|---|---|---|
| Struktur | Installer/Build aus Schema, alle Tabellen aus Kap. 9 | – |
| Stammdaten | Formulare Mitarbeiter, Projekt (+ Kontierungsmuster), Vertrag (Assistent), Zuordnung, Suche, Auswahl | Mitarbeiterimport aus HR |
| Import | Vertragsimport (ZDP90), CATS-Import mit Periodenersatz, Mapping-Tabelle, Vorschau, Importhistorie, Fehlerliste | Import-Undo-Funktion (SharePoint-Versionen genügen), LEB-Import |
| Zuordnung | Regelkaskade R0–R5 (R4/R5 konfigurierbar, Default aus), Klärungsliste + `frmKlaerung`, Strukturanalyse Vertragsimport + Vertragsgruppen | – |
| Berechnung | Alle Kennzahlen 15.1, Arbeitstagskalender, Forecast M5 + Blending + Korridor + Reichweite, Overrides | Berechnete Saisonfaktoren (manuelle Faktoren möglich, Default 1) |
| Ampel | Alle Indikatoren 14.2 außer `EINSATZDAUER`, konfigurierbar, Begründungstexte, Detailtabelle | Hysterese |
| Historie | **Snapshots**, Änderungsprotokoll, Vertragsänderungen | Forecastgüte |
| Dashboards | Management, Vertrag (vollständig); Listen Verträge/Risiken/Auslauf/Klärung/Importhistorie | Projekt-/Mitarbeiter-Dashboard (→ 1.1) |
| Betrieb | Rollen (UI), Sperre, Log, Versionsprüfung, AutoSave-Steuerung | Migrationsassistent (→ 1.1, wird vor erstem Update benötigt) |
| Admin | `frmKonfiguration` (Parameter, Schwellwerte, Feiertage) | Mapping-Editor als Formular (MVP: Tabelle direkt durch Admin) |

### 17.3 Akzeptanzkriterien MVP
1. Import eines realen ZDP90- und CATS-Exports ohne Code-Anpassung (nur Mapping-Tabelle).
2. Zuordnungsquote ≥ 95 % der Stunden nach Pflege der Zuordnungen/Kontierungen.
3. Kennzahlen eines Stichprobenvertrags stimmen mit manueller Nachrechnung überein (± 0,01 PT).
4. Vollständige Neuberechnung bei 1.500 Verträgen / 150.000 CATS-Zeilen < 30 s.
5. Dashboards per Dropdown umschaltbar, ohne VBA (nur Formeln). *Im POC lokal geprüft; Test in Excel im Browser erfolgt mit dem SharePoint-Test vor dem Rollout (Phase 10).*
6. Zweimaliger Import derselben Datei ändert keine Kennzahl (Idempotenz).

### 17.4 Version 1.1 (kurz nach MVP)
Projekt- und Mitarbeiter-Dashboard, Migrationsassistent, Mitarbeiterimport, Mapping-Formular,
Maßnahmenmanagement (Formular + Liste), `frmVerlaengerung` mit Folgevertrag.

---

## 18. Roadmap Version 2.0

| Thema | Inhalt | Nutzen |
|---|---|---|
| **Rechnungsabgleich** | Import SAP-Bestellentwicklung (berechnet / noch zu berechnen); Abweichung kalkulatorisch vs. fakturiert | Finanzielle Verlässlichkeit, Erkennung fehlerhafter Rechnungen |
| **Saisonalität berechnet** | 13.11, Vorschau der Wirkung | Bessere Prognose um Urlaub/Jahresende |
| **Forecastgüte** | MAPE je Vertrag/Portfolio, Kalibrierung der Gewichte | Vertrauen, Datenbasierte Parameter |
| **Szenarien** | „Was wäre wenn“: Verlängerung um X Monate, MA-Wechsel, Satzänderung | Entscheidungsvorbereitung Verlängerung |
| **Einsatzdauer/AÜG** | Indikator, Liste, Vorgängerketten | Compliance |
| **Import-Undo** | Letzten CATS-Import zurücksetzen | Bedienkomfort |
| **Leistungsnachweis-Import** | Für Externe ohne CATS | Abdeckung |
| **Reporting-Export** | Monatsbericht als PDF + „Leser-Datei“ (xlsx ohne Einzelbuchungen und ohne Code) | Breitere Verteilung ohne Datenschutzrisiko der Gesamtdatei |
| **E-Mail-Erinnerung** | Entwürfe in Outlook für fällige Entscheidungen (Outlook-Automation, nur Entwurf) | Proaktive Steuerung |
| **Ribbon** | Eigenes Menüband (customUI im xlsm) | Professionelle Bedienung |
| **Hysterese & Ampelhistorie** | „Seit wann rot?“ | Weniger Fehlalarme |
| **Plan je Monat** | Manuelle Monatsplanung je Vertrag | Echte Soll/Ist-Abweichung |
| **Strategische Option** | Datenmodell nach SharePoint-Listen/Dataverse + Power BI migrieren, sobald verfügbar | Mehrbenutzerfähigkeit, echte Berechtigungen |

---

## 19. Risiken und Grenzen der Excel-Lösung

| # | Risiko / Grenze | W | A | Gegenmaßnahme |
|---|---|---|---|---|
| R1 | **Keine echte Mehrbenutzerfähigkeit** – gleichzeitiges Schreiben führt zu Konflikten | hoch | hoch | Single-Writer, Sperrvermerk, Leser im Browser |
| R2 | **Makros blockiert** (Mark-of-the-Web, Richtlinien) | hoch | hoch | Makro-Prüftest in Phase 0 (`tools/smoketest`); je nach Ergebnis: Freigabe der SharePoint-Site durch IT, signiertes VBA-Projekt (Firmenzertifikat) oder Öffnen über OneDrive-Synchronisierung; Pilot vor Rollout |
| R3 | **Kein Zugriffsschutz innerhalb der Datei** – wer lesen darf, sieht alles (auch ausgeblendete Blätter, Blattschutz ist umgehbar) | sicher | hoch | Berechtigung nur über SharePoint; Leser-Export ohne Personendaten (V2); Datenschutzschalter |
| R4 | **Datenschutz/Mitbestimmung** nicht geklärt → Nutzung untersagt | mittel | sehr hoch | BR/DSB vor Pilot einbinden (1.13) |
| R5 | **Falsche Zuordnung CATS → Vertrag** führt zu falschen Kennzahlen | mittel | hoch | Regelkaskade, Zuordnungsquote prominent, Klärungsliste, `ZUORD_REGEL` nachvollziehbar |
| R6 | **SAP-Exportlayout ändert sich** | mittel | mittel | Mapping per Spaltenname mit Alternativen; Layoutvarianten in SAP festschreiben und dokumentieren |
| R7 | **Datei-Korruption / versehentliches Überschreiben** | niedrig | hoch | SharePoint-Versionsverlauf, Speichern vor/nach Importen, lokale Sicherungskopie |
| R8 | **AutoSave speichert Zwischenzustände** während VBA-Läufen | mittel | mittel | AutoSave während Läufen deaktivieren, „erst rechnen, dann schreiben“ |
| R9 | **Bus-Faktor** – nur eine Person versteht das Tool | hoch | hoch | Quelltext in Git, Dokumentation, Tests, klare Architektur, Entwicklerhandbuch |
| R10 | **Performance-Grenze** bei stark wachsenden CATS-Daten | niedrig | mittel | Arrays, Verdichtung nach Aufbewahrungsfrist, Grenzwert ~1 Mio. Zeilen weit entfernt |
| R11 | **Excel im Browser / Mac** führt keine Makros aus | sicher | mittel | Dashboards formelbasiert; Pflege nur Windows-Desktop (klar kommunizieren) |
| R12 | **Scheingenauigkeit des Forecasts** | mittel | mittel | Korridor, Methode sichtbar, Overrides mit Begründung |
| R13 | **Fehlende Pflege der Anreicherungsdaten** (Zuordnungen, Fristen) | hoch | hoch | Grau-Ampel macht Lücken sichtbar; Liste „Anzureichernde Verträge“; Verantwortliche je Vertrag |
| R14 | **VBA ist eine auslaufende Technologie** (keine Weiterentwicklung, aber auf absehbare Zeit unterstützt) | – | mittel | Datenmodell DB-tauglich, Logik dokumentiert und per Python-Referenz spezifiziert → portierbar |
| R15 | **UserForm-Darstellung** (DPI-Skalierung auf Notebooks/Monitoren) | mittel | niedrig | Einfache Layouts, Tests auf typischen Geräten |
| R16 | **Dateigröße** wächst über Jahre | niedrig | niedrig | Verdichtung, Archivierung abgeschlossener Verträge in Archivdatei (V2) |

**Klare Grenzen (nicht lösbar in Excel):** Revisionssichere Protokollierung, feingranulare
Berechtigungen, echte Transaktionen, Mehrbenutzer-Schreibzugriff, automatische SAP-Schnittstelle
ohne manuellen Export. Wenn eine dieser Eigenschaften zwingend wird, ist das der Auslöser für die
Migration (Roadmap: strategische Option).

---

## 20. Detaillierter Implementierungsplan für Claude Code

### 20.1 Die zentrale Randbedingung

**Claude Code kann Excel und VBA nicht ausführen** (Linux-Container, kein Office). Daraus folgt
das gesamte Vorgehen:

1. Der gesamte Code liegt als **Textdateien** im Repository (`.bas`, `.cls`, Formulardefinitionen).
2. Eine **Build-Routine in VBA** erzeugt aus dem Repository eine lauffähige `.xlsm`
   (Module importieren, Formulare erzeugen, Blätter/Tabellen aus dem Schema anlegen).
3. Alles, was ohne Excel prüfbar ist, wird **in Python im Container** geprüft:
   Schema-Konsistenz, statische VBA-Regeln, Referenzberechnung (Golden Files), Testdatengenerierung.
4. Der Entwickler (Mensch) führt Build + VBA-Tests unter Windows aus und gibt das
   **Testprotokoll** (Textdatei) ins Repo zurück → Claude Code analysiert und korrigiert.

### 20.2 Repository-Struktur

```
vertragsmonitor/
├── CLAUDE.md                    Regeln für Claude Code (Konventionen, Build, Grenzen)
├── README.md                    Übersicht + Konzeptindex
├── docs/                        Dieses Konzept, später Anwender-/Admin-/Entwicklerhandbuch
├── schema/
│   ├── sheets.csv               Blätter in Reihenfolge, zugehörige Tabelle
│   ├── columns.csv              Tabelle;Spalte;Typ;Pflicht;Quelle;Schlüssel;Beschreibung (Single Source of Truth)
│   ├── schema_version.txt       Schemaversion
│   ├── seeds.csv                Zuordnung Vorbelegungsdatei -> Tabelle
│   ├── seeds/*.csv              Konfiguration, Schwellwerte, Import-Mapping, Nummernkreise, Saison, Texte
│   └── forms/                   Formular-Layoutdefinitionen (ab Phase 3)
├── src/
│   ├── modules/*.bas            Standardmodule
│   ├── classes/*.cls            Klassenmodule
│   ├── forms/*.form.bas         Code-behind der UserForms (als Text)
│   └── workbook/ThisWorkbook.cls, Sheet-Ereignisse
├── build/
│   └── modBootstrap.bas         Einziges manuell zu importierendes Modul: Build.Run / Build.ExportAll
├── tests/
│   ├── vba/                     VBA-Testmodule (modTest_*.bas)
│   ├── data/                    Synthetische Testdaten (CSV/XLSX) – generiert
│   ├── golden/                  Erwartete Ergebnisse aus Python-Referenz
│   └── results/                 Vom Entwickler zurückgespielte Testprotokolle
└── tools/
    ├── gen_testdata.py          Synthetische SAP-Exporte (ZDP90, CATS) inkl. Sonderfälle
    ├── reference_calc.py        Referenzimplementierung Kap. 13–15
    ├── lint_vba.py              Statische Prüfungen
    └── check_schema.py          Konsistenz Schema ↔ Code
```

### 20.3 Technische Spielregeln (gehen in `CLAUDE.md`)

| Regel | Grund |
|---|---|
| `.bas/.cls`-Dateien mit **CRLF** (`.gitattributes: *.bas *.cls text eol=crlf`) | VBE-Import erwartet CRLF |
| VBA-Quelltext **nur ASCII**; Texte mit Umlauten über `T("schluessel")` aus `tbl_Text` (geladen aus `schema/seeds/texte.csv`) | VBE importiert ANSI; UTF-8-Umlaute würden zerstört. Nebeneffekt: Texte zentral pflegbar |
| `Option Explicit` in jedem Modul; keine `Select`/`Activate`; keine impliziten Blattreferenzen | Robustheit |
| Tabellen- und Spaltennamen nur über Konstanten aus `modSchema` (generiert aus `columns.csv`) | Eine Wahrheit; `check_schema.py` prüft |
| Jede öffentliche Einstiegsprozedur: Fehlerhandler + `modApp.EndBulk` im Fehlerpfad | Excel nie im Handmodus zurücklassen |
| Late Binding für alle externen Objekte | Keine Verweisprobleme |
| Klassen-Header-Attribute (`VERSION 1.0 CLASS`, `Attribute VB_Name` …) korrekt | Sonst importiert VBE Klassen als Standardmodule |
| Formulare werden per Builder über `VBComponents.Add(vbext_ct_MSForm)` + `Designer.Controls.Add` aus `schema/forms` erzeugt; Code-behind wird in das CodeModule eingefügt | `.frm` benötigt binäre `.frx`, die nicht sinnvoll im Text gepflegt werden kann |
| Build benötigt „Zugriff auf das VBA-Projektobjektmodell vertrauen“ – **nur auf dem Entwickler-PC** | End-Anwender benötigen diese Einstellung nicht |
| Keine Logik in Formularen außer UI-Steuerung | Testbarkeit |

### 20.4 Phasenplan

Jede Phase ist so geschnitten, dass sie in **einer bis drei Claude-Code-Sitzungen** umsetzbar ist und
mit einem klaren, manuell prüfbaren Ergebnis endet. Aufwandsschätzung = Gesamtaufwand inkl.
menschlicher Tests und Abstimmung.

#### Phase 0 – Klärung & Fundament (2–3 PT)
- **Mensch:** Offene Punkte (README) klären; je einen anonymisierten Beispielexport ZDP90 und CATS
  (Spaltenüberschriften + 20 Zeilen) bereitstellen; **Makro-Prüftest** ausführen
  (`tools/smoketest/ANLEITUNG.md`) → klärt K7; Verfahrensbeschreibung für BR/DSB abstimmen
  (Zweck, Datenfelder, Auswertungen, Zugriffe, Löschfristen – Claude Code liefert den Entwurf).
- **Claude Code:** `CLAUDE.md`, `.gitattributes`, Ordnerstruktur, `schema/` (sheets, columns, seeds) aus Kap. 9,
  `check_schema.py`, `lint_vba.py`.
- **Abnahme:** Schema vollständig, Skripte laufen grün.

#### Phase 1 – Bootstrap & Build (3–4 PT)
- **Claude Code:** `modBootstrap` (Run: Module importieren, Blätter/ListObjects aus `schema/`
  anlegen, Defaults laden, Schutz setzen; ExportAll: Module zurück ins Repo), `modSchema` (generiert
  per Python aus CSV), `modApp`, `modErr`, `modLog`, `modConfig`, `modText`.
- **Mensch:** Leere `.xlsm` anlegen, Bootstrap importieren, `Build.Run` ausführen, Ergebnis/Log melden.
- **Abnahme:** Reproduzierbarer Build einer Datei mit allen Blättern und leeren Tabellen; zweiter Build
  ist idempotent.

#### Phase 2 – Datenzugriff, Kalender, Tests (4–5 PT) – ✅ abgenommen (1.494 Tests grün, 5.000 Zeilen in 0,09 s)
- **Claude Code:** `clsTable` (arraybasiert, Index, Flush in einem Schreibvorgang, auch auf geschützten
  Blättern), `modIds` (Nummernkreise; statt einer Klasse, weil zustandslos), `modCalendar`
  (Osterformel, Feiertage je Bundesland, halbe Tage, Arbeitstage über kumulierte Jahresarrays, Perioden),
  `modParse`, `modFile` (CSV mit BOM/Zeichensatz, XLSX, CRC32); Testrahmen `modTestRunner` mit
  Testmodulen; `reference_calendar.py` + `gen_testdata.py` (Golden Files, Testdateien).
- Entitäts-Repositories (`clsRepo*`) wandern in Phase 3, wo die Domänenklassen entstehen.
- **Abnahme:** `Test_RunAll` unter Windows ohne Fehler; Kalenderwerte stimmen mit der Python-Referenz überein.

#### Phase 3 – Stammdatenpflege (6–8 PT) – abgenommen
Aufgeteilt, damit der riskante Masken-Generator früh unter Windows geprüft wird:
- **3a ✅ abgenommen:** Masken-Generator im Build (`schema/forms/*.csv` → UserForms über den VBA-Designer),
  `modMaint` (Speichern mit Audit, Änderungsprotokoll, Feldhoheit SAP), Projektpflege (`frmProjekt` mit
  Kontierungsmustern), `frmAuswahl` (Filterliste), Schaltflächen auf `UI_Start`.
- **3b ✅ abgenommen:** `frmMitarbeiter`, `frmSuche`, Listenblätter `L_Mitarbeiter`/`L_Projekte` (Wertetabellen,
  Doppelklick öffnet die Maske), Rollen aus `tbl_Benutzer` (Leser sehen Masken schreibgeschützt).
- **3c ✅ abgenommen:** `frmVertrag` (Assistent mit 5 Seiten), Tagessätze lückenlos über die Laufzeit,
  Zuordnungen Mitarbeiter ↔ Vertrag mit Überbuchungsprüfung, `tbl_Vertragsaenderung` mit Pflicht-Grund,
  `L_Vertraege`, Suche nach Verträgen. Die Zuordnung erfolgt im Assistenten (eigene Maske `frmZuordnung` entfällt);
  später liefert der FLM-Import die Zuordnungen. **Feldhoheit präzisiert:** SAP-Felder sind nur bei Verträgen
  aus einem Import (IMPORT_ID gefüllt) gesperrt.
- **Entscheidung:** Für die Pflege werden Datensätze als Dictionary (Spalte → Wert) an eine allgemeine
  Speicherlogik übergeben statt je Entität eine Repository-Klasse zu schreiben. *Begründung:* Audit,
  Protokoll und Feldhoheit sind für alle Tabellen gleich; Fachregeln liegen in Fachmodulen (`modProjekt` …).
  Domänenklassen (`clsVertrag` …) entstehen in Phase 6, wo gerechnet wird.
- **Abnahme:** Anlage/Bearbeitung aller Stammdaten ohne Tabellenzugriff; Änderungsprotokoll korrekt;
  SAP-Felder gesperrt.

#### Phase 4 – Vertragsimport (4–5 PT) – abgenommen
- **Quelle:** Statt ZDP90 zuerst die FLM-Auswertung „Fremdleistungsmanagement Zuordnungen“ (Kap. 11.5).
  *Begründung:* Sie liefert Bestellposition, Person, Preis und Menge in einer Datei und damit Verträge,
  externe Mitarbeiter, Tagessätze und Zuordnungen auf einmal; ZDP90 entfällt (K11 geklärt: nur Einkaufsbudget).
- **Umgesetzt:** `modImport` (Mapping aus `tbl_ImportMapping`, Kopfzeilensuche, Werteprüfung, Historie),
  `modImportFLM` (Analyse → `clsImportPlan` mit NEU/ÄNDERN/GLEICH, danach Schreiben), `frmImport`
  (Assistent mit 4 Schritten: Datei → Spalten → Prüfung/Vorschau → Ergebnis), Projektzuordnung über
  Kontierungsmuster. *Abweichung:* kein `ISapImporter`-Interface, solange es nur einen Importtyp gibt;
  die Analyse greift auf keine Tabelle zu und ist dadurch ohne Datenbestand testbar.
- **Regeln:** Bestehende Mitarbeiter werden nicht reaktiviert, nur bei Sperr-/Löschkennzeichen deaktiviert;
  geänderte Tagessätze bestehender Verträge werden nur gemeldet, nicht überschrieben; Budget-/Laufzeit-
  änderungen landen mit Grund „Import …“ in `tbl_Vertragsaenderung`. Vorbelegungen mit Modus `ERSETZEN`
  (Texte, Mapping) werden bei jedem Build erneuert.
- **Tests:** `tools/reference_import_flm.py` → `tests/golden/import_flm.csv`, Testdatei
  `tests/data/flm_sample.xlsx` (Titelzeilen, führende Nullen, Löschkennzeichen, ungültiges Datum, fehlende
  Personalnummer, zwei Personen auf einer Position, Einheit TAG); VBA-Test prüft zusätzlich, dass ein
  zweiter Import nichts ändert.
- **Mensch:** Test mit realem (anonymisiertem) Export.
- **Abnahme:** Kriterium 17.3-1 für Verträge; erneuter Import = keine Änderung.

#### Phase 5 – CATS-Import & Zuordnung (5–6 PT) – abgenommen
Aufgeteilt wie Phase 3, damit die Zuordnungslogik früh unter Windows geprüft wird:
- **5a ✅ umgesetzt:** `modImportCATS` (Periodenersatz, Statusfilter, Plausibilitätshinweise, Commit),
  `modCatsZuord` (Regelkaskade R0–R5, Bewertung mit Tagessatz am Buchungstag, Verdichtung nach
  `tbl_CATS_Monat`), Importart CATS im Assistenten mit Zeitraum, „CATS neu zuordnen“.
  `tools/reference_cats.py` + Golden File für zwei Konfigurationen (R4/R5 aus bzw. an).
  *Abweichung:* Module statt `clsImpCats`/`clsMappingService`, aus demselben Grund wie in Phase 4.
- **5a ✅ abgenommen** (Handtest 01.12.2026).
- **5b ✅ abgenommen** (Handtest 01.12.2026): `L_Klaerung` (offene Stunden je Person/Kontierung/Monat/Grund mit Vorschlag),
  `frmKlaerung` (Vertrag zuweisen bzw. ignorieren als manuelle Regel R0, Regeln anzeigen/löschen, Mitarbeiter
  aus unbekannter Personalnummer anlegen), automatische Neuzuordnung, Sicherungskopie vor jedem Import.
  Schema 4: Spalte `tbl_CATS.MA_NAME`. *Abweichung:* „Kontierungsmuster anlegen“ aus der Klärung entfällt –
  Kontierungsmuster werden in der Projektmaske gepflegt, danach „CATS neu zuordnen“.
- **Testdaten:** Echte CATS-Exporte stehen nicht zur Verfügung; die Regeln sind mit synthetischen Daten
  abgedeckt. Kriterium 17.3-1 (realer Export nur über Mapping) wird beim ersten echten Import geprüft.
- **Abnahme:** Zuordnung entspricht Golden File zu 100 %; Idempotenz (17.3-6).

#### Phase 6 – Berechnung & Forecast (6–8 PT) – abgenommen
Aufgeteilt in 6a (Kennzahlen auf Ist-Basis) und 6b (Forecast, Overrides, Snapshots):
- **6a ✅ abgenommen** (Handtest 01.12.2026, 4.217 Tests grün): `modCalc` – Datenstand, Kennzahlen 15.1 ohne Forecastteil, Raten 3M/6M/gesamt
  (saisonbereinigt), Trend, Ist-Monatsreihe, Mitarbeiter- und Projektkennzahlen; `tools/reference_calc.py` mit
  15 Szenarien und zwei Varianten (Saison aus/an). Präzisierungen in Kap. 15.7. *Abweichung:* Modul statt
  `clsCalcService`, aus demselben Grund wie in Phase 4.
- **6b ✅ abgenommen** (Handtest 01.12.2026, 7.374 Tests grün): Forecast nach Kap. 13 (Blending, effektives Ende, Monatsforecast mit Tagessatz, Korridor,
  Reichweite, Abweichungen), Overrides mit `frmForecastOverride` und Vorschau, Snapshots und Budgettrend,
  Forecast je Mitarbeiter und Projekt, `Test_Performance`. Schema 5 (`ENDE_EFF`, `FC_DELTA_*`). Regeln in Kap. 15.8.
  **Performance (Windows, 01.12.2026, im Speicher, 1.500 Verträge / 150.000 Buchungen):** zuerst 28,2 s, mit
  Ampeln 35,1 s. Ursache laut Zeitmessung je Durchgang: `CreateObject("Scripting.Dictionary")` je Monats- und
  Ampel-Detailzeile (~0,3 ms je Objekt). Nach Umstellung dieser Zeilen auf Arrays: Regelkaskade 9,0 s,
  Verdichtung 4,1 s, Kennzahlen/Forecast 7,7 s, Ampeln 1,7 s – **zusammen 22,5 s** (Grenze 30 s).
  *Regel für weitere Entwicklung:* in Schleifen über Verträge/Buchungen keine Dictionaries je Element erzeugen.
- **Claude Code:** `clsCalcService` (Orchestrierung 7.3), Kennzahlen 15.1, `IForecastMethod` +
  Implementierungen, Korridor, Reichweite, Trend, Overrides (`frmForecastOverride`), Snapshots,
  `tbl_Forecast_Monat`; Referenzimplementierung vollständig, Golden Files für ≥ 15 Szenarien
  (neu, beendet, Satzwechsel, Austritt, Override, keine Buchungen, Überbuchung …).
- **Abnahme:** Alle Szenarien ± 1e-6 gegen Golden Files; Performance-Test 17.3-4 mit generierten
  Massendaten.

#### Phase 7 – Ampel & Listen (3–4 PT) – abgenommen
- **7a ✅ abgenommen** (Handtest und Performance 01.12.2026): `modAmpel` – 13 Vertragsindikatoren, Gesamtampel, Begründung, Exposure, Risiko-Score,
  `tbl_Ampel_Detail`, Mitarbeiter- (inkl. Überbuchung, Datenschutzschalter) und Projektampel (inkl. Projektbudget);
  `tools/reference_ampel.py`. Präzisierungen in Kap. 14.5a. *Abweichung:* Modul statt `IRiskIndicator`/`clsRiskService`.
- **7b ✅ abgenommen** (Tests, automatisierter Handtest `Test_Handtest` und Performance 01.12.2026): Listen `L_Vertraege` (KPIs mit Ampel), `L_Risiken`,
  `L_Auslauf`, `L_ImportHistorie` (Regeln Kap. 16.8, `tools/reference_listen.py`), `frmKonfiguration` mit Reitern
  Parameter und Ampel-Schwellwerte (`modKonfiguration`), Zahlenformate (Raten 4 Nachkommastellen,
  Restreichweite „> 60“). Neuer Parameter `VERL_HINWEIS_FC_QUOTE`.
  *Performance:* Vor 7b wurden alle verbleibenden Dictionaries je Datensatz ersetzt: Tabellen-, Ergebnis- und
  Importzeilen sind `clsRow` (Werte-Array mit gemeinsamem Feldindex), Ist je Vertrag als `MON_VP`
  („Vertrag|Periode“), Hilfs-Dictionaries werden je Durchgang wiederverwendet. Damit sind auch Neuberechnung
  (`Recalculate`) und CATS-Import (ein Dictionary je Excel-Zeile) entlastet.
  Performance-Test danach **20,2 s** (vorher 22,5 s): Kennzahlen/Forecast 1.500 Verträge 4,1 s (vorher 7,7 s),
  Ampeln 0,8 s (vorher 1,7 s); verbleibend Regelkaskade 9,3 s, Verdichtung 4,1 s, BuildInputs 2,7 s.
- **Claude Code:** `IRiskIndicator` + Indikatoren, `clsRiskService`, Begründungstexte, Risiko-Score,
  `tbl_Ampel_Detail`, `clsListService` (`L_*`), `frmKonfiguration` (Schwellwerte).
- **Abnahme:** Ampel-Szenarien gegen Golden Files; Schwellwertänderung wirkt nach Neuberechnung.

#### Phase 8 – Dashboards (4–5 PT) – in Arbeit
- **8a ✅ abgenommen** (Tests, Dashboard-Test, Handtest und PDF 01.12.2026): `modDashboard` (Builder), `DB_Management` mit Filtern,
  Kacheln, Terminen, Toplisten, drei Diagrammen und PDF-Export (Kap. 16.9); `tools/reference_dashboard.py`,
  Test `modTest_Dashboard` im Handtest-Lauf.
- **8b – umgesetzt, Abnahme unter Windows steht aus:** `DB_Vertrag` und `DB_Projekt` (Kap. 16.10), Drilldown per
  Doppelklick, PDF je Dashboard; Referenz und Test erweitert.
- **8c – umgesetzt, Abnahme unter Windows steht aus:** `DB_Mitarbeiter` (Kap. 16.11) mit `tbl_MA_Monat`;
  automatische Freigabe importierter Verträge (`modFreigabe`, Kap. 11.5a) mit Liste `L_Freigabe`.
- **Claude Code:** Dashboard-Aufbau per VBA-Builder (Layout, Formeln, benannte Bereiche, Charts,
  bedingte Formatierung) – reproduzierbar statt Handarbeit; PDF-Export.
- **Mensch:** Layout-Review, Test in Excel im Browser.
- **Abnahme:** 17.3-5; alle 12 Managementfragen anhand Testdaten beantwortbar (Checkliste).

#### Phase 9 – Härtung & Pilot (5–7 PT) – in Arbeit
- **9a – umgesetzt, Abnahme unter Windows steht aus:** restliche Masken aus Kap. 10 – `frmMassnahme` + `L_Massnahmen`,
  `frmVerlaengerung` (Folgevertrag anlegen/verknüpfen, `modVerlaengerung`), `frmKonfiguration` Reiter Feiertage und
  Saisonfaktoren (Berechnung nach Kap. 13.11, `tools/reference_saison.py`), `frmBenutzer` (Schutz vor
  Selbstaussperrung), `frmMeldung`; Single-Writer-Sperre `modSperre` (Import, Neuberechnung, Neuzuordnung,
  Hinweis beim Öffnen); Handbücher `docs/handbuch/`.
  *Bewusst nicht umgesetzt:* `frmImportMapping` (Mapping wird im Repository gepflegt und beim Build ersetzt),
  `frmFortschritt` (Statusleiste genügt).
- **9b – Pilot-Anpassungen, Abnahme unter Windows steht aus:** Import-Mapping an die echten FLM-/CATS-Exporte
  angepasst (Kopfzeilenprüfung `tools/check_export_headers.py`), gelöschte Personenzuordnungen
  (`Löschkz-Zuordnung`) werden nicht importiert; **Jahresziele** je Vertrag und Kalenderjahr (Kap. 13.12a):
  `tbl_Jahresziel`, `frmJahresziel`, Berechnung `tbl_Jahr_Kennzahl`, Ampel `JAHRESZIEL_UEBER/UNTER`,
  Liste `L_Jahresziele`, Abschnitt im Vertrags-Dashboard.
- **9c – Produktionsreife, Abnahme unter Windows steht aus:** Update-Weg „neue Version bauen, Daten aus alter Version
  übernehmen“ (`modUebernahme`, Administratorhandbuch Kap. 4), Härtung nach Review der Import- und Rechenpfade,
  Go-live-Checkliste `docs/handbuch/04_Inbetriebnahme.md`; Verdichtung alter CATS-Einzelbuchungen (`modCatsArchiv`,
  Kap. 12.5); Startseite nach Aufgaben gegliedert (Monatsablauf, Auswertungen, Pflegen, Listen, Verwaltung). *Offen:* Pilot mit echten Daten.
- Fehlerszenarien (Abbruch mitten im Import,
  verwaiste Sperre), Dokumentation (Anwender-/Admin-/Entwicklerhandbuch), Pilot mit 1–2 Projekten,
  Feedback-Runde, Bugfixing.
- **Abnahme:** Alle MVP-Akzeptanzkriterien 17.3 erfüllt, Pilotnutzer bestätigen Nutzen.

#### Phase 10 – Überführung nach SharePoint (2–3 PT, nach dem POC)
- Makro-Prüftest Schritt 2 (Öffnen von SharePoint, ggf. über synchronisierten Ordner) → K7 klären;
  je nach Ergebnis Freigabe der Site oder Signatur mit Firmenzertifikat über die IT.
- Sperre, AutoSave-Steuerung und Speichern auf SharePoint testen; Dashboards in Excel im Browser prüfen.
- Berechtigungen der Bibliothek festlegen (Pflegende schreiben, alle anderen lesen).
- **Abnahme:** Akzeptanzkriterium 17.3-5 im Browser erfüllt; Import und Neuberechnung laufen aus der
  SharePoint-Datei fehlerfrei.

**Summe MVP:** ca. **42–55 PT** inkl. Test und Abstimmung (bei Claude-Code-Unterstützung realistisch
eher am unteren Ende, der menschliche Test- und Klärungsanteil bleibt jedoch bestehen).

### 20.4a Update-Weg im Betrieb
Die Produktivdatei wird nicht dort gebaut, wo das Repository liegt. Updates: neue leere Mappe bauen, auf dem
Arbeitsrechner öffnen, „Daten aus alter Version“ (`modUebernahme`): gepflegte Tabellen und Historie werden
spaltenweise per Name kopiert, `tbl_Config`/`tbl_Schwellwert`/`tbl_Nummernkreis` gemischt, Ergebnisse neu
berechnet, Texte und Mapping aus dem Repository. Neue Spalten bleiben leer, entfallene werden im Bericht genannt –
ein Migrationsskript je Version ist damit nur bei Umdeutungen von Spalten nötig.

### 20.5 Arbeitsweise pro Claude-Code-Sitzung

1. Sitzung startet mit Verweis auf Phase und Abschnitt dieses Konzepts.
2. Claude Code liest `CLAUDE.md`, Schema und betroffene Module.
3. Umsetzung + Python-Prüfungen (`lint_vba.py`, `check_schema.py`, `reference_calc.py`) im Container.
4. Commit auf Feature-Branch mit Beschreibung, **was der Mensch unter Windows testen muss**.
5. Mensch: `Build.Run`, `Test.RunAll` → `tests/results/<datum>.txt` committen (+ ggf. `Build.ExportAll`,
   falls im VBE nachgebessert wurde).
6. Nächste Sitzung: Claude Code wertet Ergebnisse aus, korrigiert, fährt fort.

### 20.6 Beispiel-Auftrag für die erste Umsetzungssitzung

> Setze Phase 0 und Phase 1 aus `docs/08_Release_Risiken_Implementierung.md` um.
> Lege `schema/columns.csv` vollständig gemäß `docs/02_Datenmodell_und_Tabellen.md` Kap. 9 an,
> erstelle `tools/check_schema.py`, `tools/lint_vba.py` und den Generator für `modSchema.bas`.
> Implementiere `build/modBootstrap.bas` sowie `modApp`, `modErr`, `modLog`, `modConfig`, `modText`
> gemäß den Regeln in `CLAUDE.md`. Liefere am Ende eine Schritt-für-Schritt-Anleitung, wie ich den
> Build unter Windows ausführe, und welche Ausgabe ich zurückmelden soll.
