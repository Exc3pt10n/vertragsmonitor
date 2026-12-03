# Teil B – Datenmodell und Tabellendefinitionen

Kapitel 4 (fachlich), 5 (technisch) und 9 (alle Tabellen).

---

## 4. Fachliches Datenmodell

### 4.1 Entitäten

| Entität | Beschreibung | Führendes System |
|---|---|---|
| **Mitarbeiter** | Interne und externe Personen, die Leistung erbringen | SAP HR (intern) / Excel (extern) |
| **Lieferant** | Externer Vertragspartner (SAP-Kreditor) | SAP |
| **Organisationseinheit** | OE/Kostenstelle des Mitarbeiters bzw. des Bedarfsträgers | SAP |
| **Projekt** | Steuerungsobjekt mit Budget und Verantwortlichem | SAP PS / Excel |
| **Kontierungsobjekt** | PSP-Element, Auftrag, Kostenstelle – worauf in CATS gebucht wird; gehört zu einem Projekt | SAP |
| **Vertrag** | Bestellung/Beauftragung mit Laufzeit und Budget | SAP (Kopfdaten) + Excel (Anreicherung) |
| **Vertragskondition** | Tagessatz/Stundensatz mit Gültigkeit | SAP / Excel |
| **Vertragsänderung** | Nachtrag: Budget-/Laufzeitänderung mit Datum und Grund | Excel (bzw. aus Import-Diff) |
| **Vertragszuordnung** | Welcher Mitarbeiter arbeitet wann auf welchem Vertrag (n:m) | Excel |
| **Zeitbuchung** | CATS-Einzelbuchung (Person, Datum, Stunden, Kontierung) | SAP CATS |
| **Monatsverbrauch** | Verdichtung Zeitbuchung je Vertrag/MA/Monat | CALC |
| **Kennzahl** | Berechnete KPIs je Vertrag zum Datenstand | CALC |
| **Forecast-Snapshot** | Historisierte Kennzahlen je Datenstand | CALC |
| **Ampelbewertung** | Indikatorergebnisse je Vertrag | CALC |
| **Maßnahme** | Steuerungsmaßnahme zu einem Vertrag | Excel |
| **Import** | Protokoll eines Importlaufs | System |
| **Konfiguration / Schwellwert / Kalender / Mapping** | Steuerungsparameter | Excel (Admin) |

### 4.2 Beziehungen (ER-Übersicht)

```
Lieferant 1───n Vertrag n───1 Projekt 1───n Kontierungsobjekt
                  │  │                              │
                  │  └──1───n Vertragskondition     │
                  │  └──1───n Vertragsänderung      │
                  │  └──1───n Maßnahme              │
                  │                                 │
                  1                                 │
                  n                                 │
          Vertragszuordnung                         │
                  n                                 │
                  1                                 │
Lieferant 1───n Mitarbeiter 1───n Zeitbuchung n─────┘
   (Default)                          │ n
                                      │ (zugeordnet über Regelkaskade)
                                      1
                                   Vertrag

Vertrag 1───1 Kennzahl (aktueller Datenstand)
Vertrag 1───n Forecast-Snapshot (je Datenstand)
Import  1───n Zeitbuchung / Vertrag (Herkunft)
```

### 4.3 Fachliche Regeln

1. Ein Vertrag gehört **genau einem** Projekt (Haupt-Projekt). Mehrprojekt-Bestellungen werden in
   SAP über Positionen abgebildet → **eine Bestellposition = ein Vertrag** im Tool.
   *Begründung:* Kontierung (und damit Projekt) hängt in SAP an der Position, nicht am Kopf.
2. Ein Mitarbeiter kann gleichzeitig mehreren Verträgen zugeordnet sein; Zuordnungen haben `GueltigAb/Bis`.
3. Der Lieferant eines externen Mitarbeiters ist ein **Default**; maßgeblich ist der Lieferant des Vertrags
   (Personaldienstleister-Wechsel kommen vor).
4. Interne Verträge haben keinen Lieferanten, aber einen internen Verrechnungssatz.
5. Eine Zeitbuchung wird **höchstens einem** Vertrag zugeordnet oder landet im Klärungsvorrat.
6. Vertragsstatus wird teilweise **abgeleitet** (z. B. `AKTIV` → `ABGELAUFEN` bei Enddatum < Datenstand),
   kann aber manuell auf `GEKUENDIGT`/`STORNIERT` gesetzt werden.

---

## 5. Technisches Datenmodell

### 5.1 Grundsatzentscheidungen

| Entscheidung | Begründung |
|---|---|
| Jede Tabelle ist ein **Excel-ListObject** (intelligente Tabelle) auf einem eigenen Blatt, beginnend in A1 | Wächst dynamisch, per Name adressierbar, Formeln nutzen strukturierte Verweise, Power-Query-/Power-BI-tauglich |
| Ein Blatt = eine Tabelle | Keine Kollisionen beim Wachsen; einfacher Code |
| **Technische Schlüssel** (`MA_ID`, `VERTRAG_ID` …) als Text mit Präfix (`MA000123`) | Externe ohne Personalnummer, Verträge vor SAP-Anlage; Präfix verhindert Verwechslung von Zahlen-IDs; Text verhindert Excel-Autoformatierung |
| Fachliche SAP-Schlüssel (`PERNR`, `EBELN`, `EBELP`) als eigene Spalten, **eindeutig wenn gefüllt** | Import-Abgleich |
| Spaltennamen in `GROSS_MIT_UNTERSTRICH`, ohne Umlaute | Robust in VBA, Formeln, CSV, späterer DB-Migration |
| Datumswerte als echtes Excel-Datum (Double), nie als Text | Rechnen, Filtern |
| Beträge als Double, Darstellung via Zahlenformat; Rundung erst in Anzeige | Keine Rundungskumulation |
| Jede Stammdatentabelle hat `ANGELEGT_AM/VON`, `GEAENDERT_AM/VON`, `IMPORT_ID` (wo zutreffend), `AKTIV` | Audit, Soft-Delete |
| **Soft-Delete** statt Löschen bei Stammdaten | Referenzielle Integrität ohne DB-Engine |
| Fremdschlüssel werden durch die Repository-Schicht geprüft, nicht durch Excel | Excel kennt keine Constraints |
| Spaltenzugriff in VBA **nur über Spaltennamen** (gecachte Name→Index-Map) | Spaltenreihenfolge darf sich ändern, ohne dass Code bricht |

### 5.2 Mengengerüst und Performance-Ableitung

| Tabelle | Zeilen (Annahme) | Zugriffsmuster |
|---|---|---|
| Mitarbeiter | 500 | Dictionary-Index im Speicher |
| Verträge | 1.500 | Dictionary-Index, Objektmodell |
| CATS-Einzelbuchungen | 150.000/Jahr, max. 3 Jahre = 450.000 | **Nur Array-Verarbeitung**, nie zellweise; nach Aufbewahrungsfrist verdichten |
| CATS-Monat | ~ 18.000/Jahr | Basis aller Berechnungen |
| Snapshots | ~ 18.000/Jahr | Anhängen, selten lesen |

Excel verkraftet das problemlos (≈ 1 Mio. Zeilen/Blatt), **wenn** konsequent mit Arrays
(`Range.Value` → `Variant()`) gearbeitet wird. Zellweiser Zugriff wäre um Faktor 100–1000 langsamer.

### 5.3 Schlüsselvergabe

Nummernkreise in `tbl_Nummernkreis` (`OBJEKT`, `PRAEFIX`, `LETZTE_NR`). Vergabe nur über
`clsIdGenerator`. *Begründung:* `MAX()+1` über die Tabelle bricht bei gelöschten/archivierten Zeilen.

---

## 9. Definition aller Tabellen

Legende Spalte **Q** (Quelle/Feldhoheit): `S` = SAP-Import (im Formular gesperrt), `E` = Excel-Pflege,
`C` = berechnet, `Y` = System (automatisch). **P** = Pflicht.

Gemeinsame Audit-Spalten (bei allen Stammdaten- und Bewegungstabellen, unten nicht wiederholt):
`ANGELEGT_AM` (Datum/Zeit), `ANGELEGT_VON` (Text), `GEAENDERT_AM`, `GEAENDERT_VON`.

### 9.1 Stammdaten

#### `tbl_Mitarbeiter` (Blatt `D_Mitarbeiter`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| MA_ID | Text | ✔ | Y | Technischer Schlüssel `MA000001` |
| PERNR | Text | (✔) | S/E | SAP-Personalnummer (Text, führende Nullen!) – **Pflicht, wenn CATS_RELEVANT**, auch für Externe (K1) |
| NACHNAME | Text | ✔ | S/E | |
| VORNAME | Text | ✔ | S/E | |
| MA_ART | Text | ✔ | E | `INTERN` / `EXTERN` |
| OE | Text | | S/E | Organisationseinheit |
| KOSTENSTELLE | Text | | S/E | |
| LIEFERANT_ID | Text | | E | Default-Lieferant (nur extern) |
| EINTRITT | Datum | | S/E | |
| AUSTRITT | Datum | | S/E | Begrenzt Forecast |
| STATUS | Text | ✔ | E/C | `AKTIV`, `INAKTIV`, `AUSGESCHIEDEN` |
| CATS_RELEVANT | Bool | ✔ | E | Erwartet das Tool CATS-Buchungen? (Grau-Ampel-Logik) |
| BEMERKUNG | Text | | E | |
| AKTIV | Bool | ✔ | Y | Soft-Delete |

#### `tbl_Lieferant` (Blatt `D_Lieferant`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| LIEFERANT_ID | Text | ✔ | S | SAP-Kreditornummer (LIFNR) als Schlüssel |
| NAME | Text | ✔ | S | |
| AKTIV | Bool | ✔ | Y | |

#### `tbl_Projekt` (Blatt `D_Projekt`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| PROJEKT_ID | Text | ✔ | S/E | SAP-Projektdefinition oder eigener Schlüssel |
| PROJEKTNAME | Text | ✔ | S/E | |
| VERANTWORTLICHER | Text | | E | |
| BUDGET_EUR | Double | | S/E | Projektbudget (für F17) |
| STATUS | Text | ✔ | E | `PLANUNG`, `AKTIV`, `ABGESCHLOSSEN` |
| AKTIV | Bool | ✔ | Y | |

#### `tbl_Kontierung` (Blatt `D_Kontierung`) – Mapping Kontierungsobjekt → Projekt
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| KONTIERUNG | Text | ✔ | E | PSP-Element, Auftrag, Kostenstelle, **oder Muster** mit `*` (z. B. `P-4711*`) |
| KONT_TYP | Text | ✔ | E | `PSP`, `AUFTRAG`, `KST` |
| PROJEKT_ID | Text | ✔ | E | |
| PRIORITAET | Int | ✔ | E | Bei mehreren Mustertreffern gewinnt die niedrigste |

*Begründung Musterunterstützung:* PSP-Hierarchien haben oft hunderte Elemente; ein Präfix je Projekt
reduziert die Pflege auf eine Zeile.

### 9.2 Verträge

#### `tbl_Vertrag` (Blatt `D_Vertrag`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| VERTRAG_ID | Text | ✔ | Y | `V000001` |
| VERTRAGSNR | Text | | E | Interne/juristische Vertragsnummer |
| SAP_EBELN | Text | | S | Bestellnummer |
| SAP_EBELP | Text | | S | Bestellposition |
| SAP_KONTRAKT | Text | | S | Rahmenvertrag/Kontrakt (Abruf-Bezug) |
| KONTIERUNG | Text | | S/E | PSP-Element der Bestellposition (EKKN) – **Hauptschlüssel der CATS-Zuordnung** (K1); bei Mehrfachkontierung das führende PSP-Element |
| VERTRAGSGRUPPE_ID | Text | | E/C | Bündelung mehrerer Positionen zu einem fachlichen Vertrag (K3); Vorschlag beim Import: gleiche Bestellung oder gleicher Kontrakt |
| BEZEICHNUNG | Text | ✔ | S/E | Kurztext |
| PROJEKT_ID | Text | ✔ | E | |
| PROJEKTLEITER | Text | | E | |
| VERTRAGSVERANTW | Text | ✔ | E | Wer entscheidet über Verlängerung |
| LIEFERANT_ID | Text | | S | Leer bei intern |
| VERTRAGSART | Text | ✔ | E | `EXTERN_DL`, `EXTERN_ANUE`, `EXTERN_WERK`, `INTERN` |
| STATUS | Text | ✔ | E/C | `ENTWURF`, `AKTIV`, `ABGELAUFEN`, `GEKUENDIGT`, `STORNIERT`, `ABGESCHLOSSEN` |
| START | Datum | ✔ | S/E | |
| ENDE | Datum | ✔ | S/E | |
| VERL_OPTION | Bool | ✔ | E | Verlängerungsoption vorhanden |
| VERL_OPTION_BIS | Datum | | E | Spätestes Ende bei Ausübung |
| VERL_BEDARF | Text | | E | `UNKLAR`, `JA`, `NEIN` – fachliche Einschätzung |
| KUEND_FRIST_TAGE | Int | | E | Kündigungsfrist in Tagen |
| BESCHAFF_VORLAUF_TAGE | Int | | E | Leer = Default aus Konfiguration |
| ABRECH_EINHEIT | Text | ✔ | E | `TAG`, `STUNDE` |
| STD_JE_PT | Double | | E | Leer = Default (8,0) |
| BUDGET_PT | Double | ✔ | S/E | Beauftragte Menge |
| BUDGET_EUR | Double | ✔ | S | Bestellwert |
| MAX_PT | Double | | E | Obergrenze inkl. Optionen |
| MAX_EUR | Double | | E | |
| VORGAENGER_ID | Text | | E | Verkettung Verlängerungen (AÜG-Dauer, Historie) |
| BEMERKUNG | Text | | E | |
| IMPORT_ID | Text | | Y | Letzter Import, der den Satz geändert hat |
| AKTIV | Bool | ✔ | Y | |

#### `tbl_Vertragsgruppe` (Blatt `D_Vertragsgruppe`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| VERTRAGSGRUPPE_ID | Text | ✔ | Y | `G000001` |
| BEZEICHNUNG | Text | ✔ | E | z. B. „Rahmenvertrag Entwicklung Lieferant X 2026“ |
| GRUPPIERUNG | Text | ✔ | E | `BESTELLUNG`, `KONTRAKT`, `MANUELL` |
| SAP_REFERENZ | Text | | S | EBELN bzw. Kontraktnummer |

Kennzahlen werden je Position berechnet und für Gruppen **summiert** (Budget, Ist, Forecast);
die Gruppenampel ist die schlechteste Positionsampel plus Forecast-Indikator auf Gruppensumme.
*Begründung:* Bei Kontrakten mit Abrufen kann eine einzelne Position knapp, die Gruppe aber im
Rahmen sein – beide Sichten sind nötig.

#### `tbl_Kondition` (Blatt `D_Kondition`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| KONDITION_ID | Text | ✔ | Y | |
| VERTRAG_ID | Text | ✔ | E | |
| GUELTIG_AB | Datum | ✔ | S/E | |
| GUELTIG_BIS | Datum | ✔ | S/E | |
| TAGESSATZ | Double | ✔ | S/E | EUR je PT (bei Stundenabrechnung: Stundensatz × STD_JE_PT, Original in STUNDENSATZ) |
| STUNDENSATZ | Double | | S/E | Informativ |

Regel: Zeiträume je Vertrag überlappungsfrei und lückenlos über die Laufzeit (Validierung).

#### `tbl_Vertragsaenderung` (Blatt `D_VertragAend`)
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| AEND_ID | Text | ✔ | Y | |
| VERTRAG_ID | Text | ✔ | Y/E | |
| DATUM | Datum | ✔ | Y/E | |
| ART | Text | ✔ | Y/E | `BUDGET`, `LAUFZEIT`, `SATZ`, `STATUS` |
| WERT_ALT | Text | | Y | |
| WERT_NEU | Text | | Y | |
| GRUND | Text | | E | |
| QUELLE | Text | ✔ | Y | `IMPORT`, `MANUELL` |

#### `tbl_Zuordnung` (Blatt `D_Zuordnung`)
Wird aus der SAP-Auswertung „Fremdleistungsmanagement Zuordnungen“ importiert (Kap. 11.5). Manuelle Pflege bleibt für interne Mitarbeiter und Sonderfälle möglich.

| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| ZUORDNUNG_ID | Text | ✔ | Y | |
| VERTRAG_ID | Text | ✔ | E | |
| MA_ID | Text | ✔ | E | |
| GUELTIG_AB | Datum | ✔ | E | |
| GUELTIG_BIS | Datum | ✔ | E | |
| KONTINGENT_PT | Double | | E | Optionaler Personenanteil am Vertragsbudget |
| AUSLASTUNG_PCT | Double | | E | Geplante Auslastung (z. B. 0,6) – für Plan-Soll und Überbuchungsprüfung |
| AKTIV | Bool | ✔ | Y | |

### 9.3 Bewegungsdaten

#### `tbl_CATS` (Blatt `D_CATS`) – Einzelbuchungen
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| CATS_KEY | Text | | S | SAP-Zähler (CATSDB-COUNTER), falls exportiert |
| PERNR | Text | ✔ | S | |
| MA_ID | Text | | C | Aufgelöst über PERNR |
| DATUM | Datum | ✔ | S | Buchungsdatum (Leistungsdatum) |
| STUNDEN | Double | ✔ | S | Vorzeichenbehaftet (Stornos!) |
| KONTIERUNG | Text | | S | PSP/Auftrag/KST |
| SAP_EBELN | Text | | S | Bestellbezug, falls vorhanden |
| SAP_EBELP | Text | | S | |
| LEISTUNGSART | Text | | S | |
| CATS_STATUS | Text | | S | z. B. 30 = genehmigt |
| PROJEKT_ID | Text | | C | Über tbl_Kontierung |
| VERTRAG_ID | Text | | C | Über Regelkaskade |
| ZUORD_REGEL | Text | | C | Welche Regel hat zugeordnet (R0…R5, OFFEN) |
| PT | Double | | C | STUNDEN / STD_JE_PT des Vertrags |
| JAHR | Int | | C | Abgeleitet – **nicht importiert** |
| MONAT | Int | | C | Abgeleitet |
| IMPORT_ID | Text | ✔ | Y | |

*Begründung `JAHR/MONAT` berechnet:* Ein importiertes Monatsfeld kann vom Datum abweichen
(Buchungsperiode ≠ Leistungsmonat). Für Verbrauchsanalysen ist das **Leistungsdatum** maßgeblich.

#### `tbl_CATS_Override` (Blatt `D_CATS_Override`) – manuelle Klärungen
| Spalte | Typ | P | Q | Beschreibung |
|---|---|---|---|---|
| PERNR | Text | ✔ | E | |
| KONTIERUNG | Text | | E | Leer = alle |
| GUELTIG_AB / GUELTIG_BIS | Datum | ✔ | E | |
| VERTRAG_ID | Text | ✔ | E | Ziel-Vertrag oder `IGNORIEREN` |
| BEGRUENDUNG | Text | ✔ | E | |

*Begründung:* Klärungen werden als **Regel** gespeichert, nicht an der Buchungszeile – sonst gehen sie
beim periodenweisen Neuimport verloren.

#### `tbl_CATS_Monat` (Blatt `D_CATS_Monat`) – Verdichtung
| Spalte | Typ | Q | Beschreibung |
|---|---|---|---|
| VERTRAG_ID | Text | C | `OFFEN` für nicht zugeordnete |
| MA_ID | Text | C | |
| PROJEKT_ID | Text | C | |
| PERIODE | Int | C | `JJJJMM` (sortierbar, eindeutig) |
| STUNDEN | Double | C | |
| PT | Double | C | |
| EUR | Double | C | PT × Tagessatz (gültig im Monat; bei Satzwechsel im Monat tagesgenau) |
| ARBEITSTAGE | Int | C | Arbeitstage des Monats im Vertragszeitraum |

### 9.4 Ergebnisse

#### `tbl_Kennzahl` (Blatt `R_Kennzahl`) – eine Zeile je Vertrag, aktueller Datenstand
| Spalte | Typ | Beschreibung |
|---|---|---|
| VERTRAG_ID, PROJEKT_ID, LIEFERANT_ID, VERTRAGSART, STATUS | Text | Denormalisiert für Dashboard-Formeln |
| BEZEICHNUNG, MA_NAMEN | Text | Für Anzeige |
| DATENSTAND | Datum | |
| START, ENDE, ENTSCHEIDUNG_BIS | Datum | |
| LAUFZEIT_AT, VERGANGEN_AT, REST_AT | Int | Arbeitstage gesamt/vergangen/rest |
| REST_KT | Int | Kalendertage bis Ende |
| ZEIT_PCT | Double | Zeitfortschritt |
| BUDGET_PT, BUDGET_EUR | Double | |
| IST_PT, IST_EUR | Double | |
| VERBRAUCH_PT_PCT, VERBRAUCH_EUR_PCT | Double | |
| REST_PT, REST_EUR | Double | |
| SOLL_PT | Double | Linearer Plan zum Datenstand |
| BURN_INDEX | Double | VERBRAUCH_PCT / ZEIT_PCT |
| AVG_PT_MONAT, AVG_EUR_MONAT | Double | Über abgeschlossene Monate |
| RATE_3M, RATE_6M, RATE_GES, RATE_FC | Double | PT je Arbeitstag |
| FC_PT_ENDE, FC_EUR_ENDE | Double | |
| FC_PT_MIN, FC_PT_MAX | Double | Korridor |
| FC_ABW_PT, FC_ABW_EUR, FC_ABW_PCT | Double | Forecast − Budget |
| MEHRKOSTEN_EUR | Double | max(0, FC_EUR − BUDGET_EUR) |
| REICHWEITE_DATUM | Datum | Budget erschöpft am |
| TREND | Text | `STEIGEND`, `STABIL`, `FALLEND` |
| TREND_STEIGUNG | Double | |
| FC_METHODE | Text | Welche Methode/Fallback |
| OVERRIDE_AKTIV | Bool | |
| AMPEL | Text | `GRUEN`, `GELB`, `ROT`, `GRAU` |
| AMPEL_WERT | Int | 0/1/2/3 (grau = 9) für Sortierung |
| AMPEL_GRUND | Text | Begründungstexte, `;`-getrennt |
| RISIKO_SCORE | Double | Für Ranking |

#### `tbl_Ampel_Detail` (Blatt `R_AmpelDetail`)
`VERTRAG_ID`, `INDIKATOR`, `MESSWERT`, `ERGEBNIS` (G/Y/R/X), `TEXT` – eine Zeile je Indikator.
*Begründung:* Drilldown „warum rot?“ ohne die Logik nachrechnen zu müssen.

#### `tbl_Snapshot` (Blatt `R_Snapshot`)
`DATENSTAND`, `VERTRAG_ID`, `IST_PT`, `IST_EUR`, `FC_PT_ENDE`, `FC_EUR_ENDE`, `BUDGET_PT`, `BUDGET_EUR`,
`AMPEL`, `RATE_FC`, `IMPORT_ID`. Schlüssel (DATENSTAND, VERTRAG_ID) – erneute Berechnung zum selben
Datenstand **ersetzt** den Snapshot.

#### `tbl_Forecast_Monat` (Blatt `R_ForecastMonat`)
`VERTRAG_ID`, `PERIODE`, `TYP` (`IST`/`FC`), `PT`, `EUR`, `KUM_PT`, `KUM_EUR`, `BUDGET_PT`, `BUDGET_EUR`
– eine Zeile je Vertrag und Monat über die gesamte Laufzeit; Datenquelle für Verlaufscharts.

#### `tbl_MA_Monat` (Phase 8c)
Je Mitarbeiter und Monat (12 Monate bis zur Periode des Datenstands): `IST_STD` = gebuchte Stunden auf berechneten
Verträgen, `SOLL_STD` = Σ Auslastung × Arbeitstage (Monat ∩ Laufzeit ∩ Zuordnung) × Std/PT (Vertrag, sonst
`STD_JE_PT_DEFAULT`). Grundlage des Auslastungsdiagramms im Mitarbeiter-Dashboard; Referenz
`reference_calc.ma_monat`.

#### `tbl_MA_Kennzahl` und `tbl_Projekt_Kennzahl`
Aggregationen je Mitarbeiter bzw. Projekt (Summen, schlechteste Ampel, Anzahl kritischer Verträge,
Auslastung = Σ Ist-Stunden / Soll-Stunden laut Zuordnung).

### 9.5 Steuerung und System

#### `tbl_Config` (Blatt `S_Config`)
`SCHLUESSEL`, `WERT`, `TYP` (`NUM`, `TEXT`, `DATUM`, `BOOL`), `BESCHREIBUNG`. Beispiele:

| Schlüssel | Default | Bedeutung |
|---|---|---|
| STD_JE_PT_DEFAULT | 8 | |
| BESCHAFF_VORLAUF_TAGE | 42 | |
| BUNDESLAND | NW | Feiertagskalender |
| FC_GEWICHT_3M / 6M / GES | 0,5 / 0,3 / 0,2 | Forecastgewichte |
| FC_MIN_MONATE_IST | 3 | Ab wann Ist-Rate voll zählt |
| FC_SAISON_AKTIV | FALSCH | MVP: aus |
| FC_SAISON_DAEMPFUNG | 0,5 | |
| CATS_STATUS_FILTER | 30 | Nur genehmigte Buchungen |
| INTERN_PERSONENBEZUG | WAHR | Datenschutzschalter |
| AUFBEWAHRUNG_MONATE_EINZEL | 24 | Danach nur Monatsaggregat |
| APP_VERSION / SCHEMA_VERSION | 1.0.0 / 1 | |

#### `tbl_Schwellwert` (Blatt `S_Schwellwert`)
`INDIKATOR`, `AKTIV`, `GELB_AB`, `ROT_AB`, `RICHTUNG` (`>=`/`<=`), `GILT_FUER_ART` (leer = alle),
`BESCHREIBUNG`. Details siehe Kap. 14.

#### `tbl_Feiertag` (Blatt `S_Feiertag`)
`DATUM`, `BEZEICHNUNG`, `BUNDESLAND` (`ALLE` oder Kürzel), `FAKTOR` (1 = ganzer Tag frei, 0,5 = halber, z. B. 24.12.).

#### `tbl_Saison` (Blatt `S_Saison`)
`MONAT` (1–12), `FAKTOR_MANUELL`, `FAKTOR_BERECHNET`, `FAKTOR_AKTIV`.

#### `tbl_ImportMapping` (Blatt `S_ImportMapping`)
`IMPORT_TYP` (`VERTRAG`, `CATS`, `MITARBEITER`), `ZIELFELD`, `QUELLSPALTE` (Überschrift im SAP-Export;
mehrere Alternativen durch `|` getrennt, z. B. `Einkaufsbeleg|Purchasing Document|EBELN`), `PFLICHT`,
`FORMAT` (`TEXT`, `DATUM_DE`, `ZAHL_DE`, `ZAHL_SAP` für nachgestelltes Minus).

#### `tbl_Import` (Blatt `S_Import`) – Importhistorie
| Spalte | Beschreibung |
|---|---|
| IMPORT_ID | `I20261201-001` |
| IMPORT_TYP | |
| ZEITPUNKT, BENUTZER | |
| DATEINAME, DATEIGROESSE, DATEI_AENDERUNG | Nachweis der Quelle |
| DATEI_HASH | Einfache Prüfsumme über Inhalt → Warnung bei Doppelimport |
| PERIODE_VON, PERIODE_BIS | Bei CATS: ersetzter Zeitraum |
| ZEILEN_GELESEN, ZEILEN_NEU, ZEILEN_GEAENDERT, ZEILEN_ERSETZT, ZEILEN_FEHLER, ZEILEN_OFFEN | |
| STD_GESAMT, STD_ZUGEORDNET | Plausibilisierung |
| STATUS | `OK`, `OK_MIT_WARNUNG`, `ABGEBROCHEN`, `ZURUECKGESETZT` |
| BEMERKUNG | |

#### `tbl_ImportFehler` (Blatt `S_ImportFehler`)
`IMPORT_ID`, `ZEILE`, `FELD`, `WERT`, `SCHWERE` (`FEHLER`/`WARNUNG`), `MELDUNG`.

#### `tbl_Aenderung` (Blatt `S_Aenderung`) – Änderungsprotokoll
`ZEITPUNKT`, `BENUTZER`, `TABELLE`, `SCHLUESSEL`, `FELD`, `WERT_ALT`, `WERT_NEU`, `QUELLE` (`FORM`/`IMPORT`).

#### `tbl_Massnahme` (Blatt `D_Massnahme`)
`MASSNAHME_ID`, `VERTRAG_ID`, `TITEL`, `BESCHREIBUNG`, `VERANTWORTLICH`, `FAELLIG`, `STATUS`
(`OFFEN`, `IN_ARBEIT`, `ERLEDIGT`), `ERGEBNIS`.

#### `tbl_ForecastOverride` (Blatt `D_FcOverride`)
`VERTRAG_ID`, `ART` (`RATE`, `END_PT`, `ENDE_EINSATZ`), `WERT`, `GUELTIG_BIS`, `BEGRUENDUNG`, Audit.
*Begründung `GUELTIG_BIS`:* Vergessene Overrides sind ein reales Problem; sie laufen automatisch aus.

#### `tbl_Jahresziel` (Blatt `D_Jahresziel`)
`JAHRESZIEL_ID` (`JZ…`), `VERTRAG_ID`, `MA_ID`, `JAHR`, `ZIEL_PT`, `BEMERKUNG`, Audit. Je Vertrag, Person und Jahr ein
Eintrag, Jahr innerhalb der Laufzeit, Person dem Vertrag zugeordnet (Kap. 13.12b).

#### `tbl_Jahresziel` mit Person, `tbl_MA_Jahr` und `tbl_MA_Jahr_Monat` (berechnet)
Ziel PT je **Vertrag, Person** (`MA_ID`) und Jahr; tägliche Auswertung je Vertrag und Person zum letzten Buchungstag
(`STICHTAG`, `IST_PT`, `SOLL_BIS_PT`, `ABW_SOLL_PT`, `RATE_PT_AT`, `RATE_4W_PT_AT`, `FC_PT`, `FC_4W_PT`, `QUOTE`,
`QUOTE_4W`, `BEDARF_PT_AT`, `OFFEN_PT`, `AMPEL`) und Monatsverlauf (Kap. 13.12b). `tbl_MA_Jahresziel` (nur Person) ist
veraltet; der Build überträgt den Inhalt.

#### `tbl_Jahr_Kennzahl` (Blatt `R_JahrKennzahl`, berechnet)
Je Vertrag und Kalenderjahr der Laufzeit: `ZIEL_PT`, `IST_PT`, `FC_PT`, `ABW_PT`, `QUOTE`, `REST_PT`, `REST_AT`,
`BEDARF_PT_AT`, `STATUS`. Die Werte des Jahres von `D` zusätzlich als `JAHR_*` in `tbl_Kennzahl`.

#### `tbl_Log` (Blatt `S_Log`)
`ZEITPUNKT`, `BENUTZER`, `LEVEL` (`INFO`, `WARN`, `ERROR`), `MODUL`, `PROZEDUR`, `MELDUNG`, `ERR_NR`.
Rotierend (max. 5.000 Zeilen).

#### `tbl_Benutzer` (Blatt `S_Benutzer`)
`KENNUNG` (Windows-Anmeldename), `NAME`, `ROLLE` (`ADMIN`, `PFLEGE`, `LESER`).
*Hinweis:* Steuert nur die **Bedienoberfläche**, ist keine Sicherheitsgrenze (siehe Kap. 19).

#### `tbl_Nummernkreis` (Blatt `S_Nummernkreis`)
`OBJEKT`, `PRAEFIX`, `STELLEN`, `LETZTE_NR`.

#### `tbl_Text` (Blatt `S_Text`)
`SCHLUESSEL`, `TEXT` – alle Benutzertexte (mit Umlauten, Platzhalter `{0}`…, `{n}` = Zeilenumbruch).
*Begründung:* Der VBA-Editor importiert Quelltext als ANSI; Umlaute im Code würden beim Import aus
UTF-8-Dateien zerstört. Texte liegen deshalb als Daten vor und sind zentral pflegbar.

#### `tbl_Sperre` (Blatt `S_System`) – Single-Writer-Sperre
`GESPERRT_VON`, `GESPERRT_SEIT`, `VORGANG`. Sperren älter als 2 h gelten als verwaist und dürfen
von ADMIN gelöst werden.
