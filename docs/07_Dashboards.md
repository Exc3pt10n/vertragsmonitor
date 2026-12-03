# Teil G – Dashboardkonzept

Kapitel 16.

## 16.1 Gestaltungsprinzipien

| Prinzip | Umsetzung | Begründung |
|---|---|---|
| **Ohne VBA lesbar** | Formeln auf `R_`-Tabellen, Auswahl per Dropdown | Excel im Browser, Leser ohne Makrofreigabe |
| **Datenstand prominent** | Jede Seite oben: „Datenstand 30.11.2026 · Import vom 04.12.2026 · CATS-Zuordnung 97 %“ | Zahlen ohne Stand sind wertlos; Zuordnungsquote zeigt Vertrauenswürdigkeit |
| **Von oben nach unten: Status → Ursache → Detail** | KPI-Kacheln, dann Ranking/Charts, dann Tabellen | Lesefluss von Entscheidern |
| **Ampel nie ohne Text** | Spalte „Grund“ neben jeder Ampel | Siehe V7 |
| **Farben sparsam** | Ampelfarben nur für Status; Charts in neutralen Tönen, Budgetlinie als Referenz | Farbe muss Bedeutung tragen; Rot/Grün zusätzlich mit Symbol (●▲■) wegen Farbsehschwäche |
| **Feste Layoutbreite** | Druckbereich A4 quer je Dashboard | Wird in Lenkungskreisen als PDF verteilt |
| **Drilldown** | Hyperlink-Formeln/Doppelklick (VBA, wenn verfügbar) von Liste → Vertrags-Dashboard | Desktop-Komfort, Browser-Fallback über Dropdown |

## 16.2 Beantwortung der Managementfragen

| # | Frage | Antwort im Tool |
|---|---|---|
| 1 | Ist der Budgetabfluss planmäßig? | `BURN_INDEX` + Ist-vs-Soll-Chart (Vertrags-DB), Indikator `BURN_INDEX` |
| 2 | Wird der Vertrag ausgeschöpft? | `FC_PT_ENDE / BUDGET_PT`; Indikator `UNTERAUSSCHOEPFUNG` |
| 3 | Wird der Vertrag überzogen? | `FC_PT_ENDE` vs. `BUDGET_PT` und `MAX_PT`; Indikator `FORECAST` |
| 4 | Wird das Budget überschritten? | `FC_EUR_ENDE` vs. `BUDGET_EUR`; `MEHRKOSTEN_EUR` |
| 5 | Reichen die Rest-PT bis Vertragsende? | `REICHWEITE_DATUM` vs. Ende; Indikator `REICHWEITE` |
| 6 | Wie lange reicht das Restbudget? | `REICHWEITE_DATUM`, `RESTREICHWEITE_MONATE` |
| 7 | Welche Verträge laufen in 30/60/90 Tagen aus? | `L_Auslauf`, Kachel im Management-DB |
| 8 | Welche benötigen vermutlich eine Verlängerung? | `L_Auslauf` Filter: Entscheidung fällig **und** (`FC ≥ 90 % Budget` oder Trend steigend oder `VERL_BEDARF = JA`) – Heuristik „Leistung wird weiter gebraucht“ |
| 9 | Welche Mitarbeiter sind kritisch? | `DB_Mitarbeiter`/Top-Liste „MA mit kritischen Verträgen“ (Datenschutzhinweis 1.13) |
| 10 | Welche Projekte haben das höchste Risiko? | Projekt-Ranking nach Σ Exposure (14.5) |
| 11 | Welche Verträge verursachen die höchsten Kosten? | Top 10 nach `IST_EUR` und nach `FC_EUR_ENDE` |
| 12 | Höchste Forecast-Abweichung? | Top 10 nach `|FC_ABW_EUR|` **und** nach Forecast-Änderung ggü. Vormonat (Budgettrend) |

## 16.3 Management-Dashboard (`DB_Management`)

```
┌───────────────────────────────────────────────────────────────────────────────┐
│ Vertragsmonitor – Management      Datenstand 30.11.2026 · Zuordnung 97,3 %    │
├────────────┬────────────┬────────────┬────────────┬────────────┬──────────────┤
│ Aktive     │ Kritisch   │ MA mit     │ Budget-    │ Forecast   │ Erwartete    │
│ Verträge   │ ● rot / ▲  │ krit. Vertr│ verbrauch  │ gesamt     │ Mehrkosten   │
│   142      │ 9 / 23     │   14       │ 61 % (Zeit │ 103 % des  │ 412 T€       │
│            │ (grau: 4)  │            │ 58 %)      │ Budgets    │              │
├────────────┴────────────┴───────┬────┴────────────┴────────────┴──────────────┤
│ Ampelverteilung (Balken)        │ Budget vs. Forecast je Projekt (Balken,     │
│ nach Vertragsart                │ Budget als Marker)                          │
├─────────────────────────────────┼─────────────────────────────────────────────┤
│ Entscheidungen fällig:          │ Prognoseverlauf Gesamt (Linie: FC_EUR je    │
│  überfällig 3 · ≤30 T 6 · ≤60 T │ Datenstand vs. Budget)                      │
│ Auslauf: ≤30 4 · ≤60 7 · ≤90 12 │                                             │
├─────────────────────────────────┴─────────────────────────────────────────────┤
│ Top 10 Risiken: Ampel | Vertrag | Projekt | Lieferant | Ende | FC % | Mehrk.€ |│
│                 Grund                                                          │
├────────────────────────────────────────────────────────────────────────────────┤
│ Top 5 Forecast-Veränderung ggü. Vormonat  │  Top 5 Kosten (FC EUR)            │
└────────────────────────────────────────────────────────────────────────────────┘
```
Filter (Dropdowns oben rechts): Vertragsart, Verantwortlicher (Vertragsverantwortlicher, sonst Verantwortlicher des Projekts), Lieferant – über
`FILTER`-Bedingungen in allen Formeln. *Begründung:* Bereichsleiter wollen „ihren“ Ausschnitt ohne
eigenes Dashboard.

## 16.4 Projekt-Dashboard (`DB_Projekt`)
- **Auswahl:** Projekt (Dropdown aus `tbl_Projekt_Kennzahl`).
- **Kopf:** Projektname, Verantwortlicher, Projektbudget, Σ Vertragsbudgets, Σ Ist, Σ FC, Abdeckung,
  Projektampel mit Grund.
- **Budgetübersicht:** Wasserfall/gestapelte Balken: Ist | Forecast-Rest | Rest bis Budget bzw. Überschreitung.
- **Verlauf:** Kumuliertes Ist + Forecast aller Projektverträge vs. Σ Budget (aus `tbl_Forecast_Monat`).
- **Vertragsliste:** alle Verträge des Projekts mit Ampel, MA, Ende, Entscheidung, Verbrauch %, FC %, Grund.
- **Risikoliste:** gelb/rot sortiert nach Exposure, inkl. offener Maßnahmen.

## 16.5 Mitarbeiter-Dashboard (`DB_Mitarbeiter`)
- **Auswahl:** Mitarbeiter (Dropdown; bei Datenschutzschalter nur Externe).
- **Kopf:** Name, Art, OE, Lieferant, Ein-/Austritt, Anzahl Verträge, Ampel.
- **Verträge:** alle (aktiv + historisch) mit Zeitraum, Budget, Ist, FC, Ampel – als Zeitleiste
  (Gantt per bedingter Formatierung über Monatsspalten). *Begründung:* Lücken und Überlappungen von
  Verträgen werden visuell sofort sichtbar.
- **Auslastung:** Monatsbalken Ist-Stunden vs. Soll (Auslastung × Arbeitstage × Std/PT), 12 Monate.
- **Budgetstatus / Forecast:** je Vertrag Kurzwerte; kumulierte Einsatzdauer (Externe).

## 16.6 Vertrags-Dashboard (`DB_Vertrag`)
- **Auswahl:** Vertrag (Dropdown; Drilldown setzt den Wert).
- **Stammdaten:** Nummern, Projekt, Lieferant, Art, Status, Laufzeit, Option, Kündigungsfrist,
  Entscheidungstermin, Verantwortliche, zugeordnete MA, Konditionen.
- **Ist-Werte:** Kacheln Verbrauch PT/EUR (Ist / Budget / %), Zeitfortschritt, Burn-Index, Rest.
- **Chart 1 – Burn-up:** kumuliertes Ist (durchgezogen), Forecast (gestrichelt) mit Korridor
  (Fläche min/max), Budgetlinie, Max-Linie, Soll-Linie, Markierung Datenstand und Entscheidungstermin.
  *Das zentrale Diagramm – beantwortet Fragen 1–5 auf einen Blick.*
- **Chart 2 – Monatsverbrauch:** PT je Monat (Balken) + Rate je Arbeitstag (Linie) → Trend.
- **Chart 3 – Prognoseverlauf:** FC_PT_ENDE je Snapshot vs. Budget.
- **Ampel-Detail:** alle Indikatoren mit Messwert, Schwelle, Ergebnis (aus `tbl_Ampel_Detail`).
- **Forecast-Details:** Methode, r3/r6/rg/r_fc, Override mit Begründung und Ablauf.
- **Änderungshistorie & Maßnahmen:** letzte 10 Einträge.
- **Jahresziele:** Felder „Jahresziel PT“ und „Forecast 31.12.“ im Kopf (Jahr des Datenstands), Tabelle je
  Kalenderjahr (Ziel, Ist, Forecast, Abweichung, Status) aus `tbl_Jahr_Kennzahl`; Button „Jahresziele“ öffnet
  die Pflege. Liste `L_Jahresziele`: alle Verträge mit Ziel im laufenden Jahr, schlechteste Jahresampel und
  größte Abweichung zuerst, mit nötigen PT je Arbeitstag (Kap. 13.12a).

## 16.7 Technische Umsetzung der Dashboards
- Auswahlzelle mit Datenüberprüfung → Liste aus benanntem Bereich (`=SORTIEREN(EINDEUTIG(...))`).
- Werte per `XVERWEIS` auf `tbl_Kennzahl`; Listen per `FILTER`/`SORTIEREN.NACH`/`ÜBERNEHMEN`.
- Charts referenzieren **benannte Bereiche** über Hilfsspalten (Charts können Spill-Bereiche nicht
  direkt nutzen; benannte Bereiche mit `=Blatt!$A$10#` schon).
- Ampelsymbole per bedingter Formatierung (Symbolsätze bzw. Füllfarbe + Unicode-Zeichen).
- Keine volatilen Funktionen (`INDIREKT`, `BEREICH.VERSCHIEBEN`, `HEUTE`) → schnelle Neuberechnung,
  keine Änderungsmarkierung beim bloßen Öffnen im Browser.
- Export: Button „Als PDF“ (VBA, Desktop) für Lenkungskreise.

## 16.8 Umsetzung Phase 7b – Auswertungslisten

Die Listen sind Wertetabellen auf `L_`-Blättern (Variante B, Kap. 6.3), die `modListen` nach jeder
Neuberechnung (`L_Vertraege`, `L_Risiken`, `L_Auslauf`) bzw. nach Importen (`L_ImportHistorie`) neu schreibt.
Spezifikation und Erwartungswerte: `tools/reference_listen.py` → `tests/golden/listen.csv`.
Bezugstag aller Tagesangaben ist wie bei den Ampeln der Datenstand `D` (steht in Zeile 2 jeder Liste).

| Liste | Inhalt | Auswahl und Reihenfolge |
|---|---|---|
| `L_Vertraege` | alle Verträge mit Ampel, Verbrauch, Zeit %, Burn-Index, Rate, Forecast, Reichweite, Entscheidung, Grund | Tabellenreihenfolge |
| `L_Risiken` | Ampel, Rang, Ende, Budget, Forecast, Mehrkosten, Exposure, Risiko-Score, Grund, Mitarbeiter | Ampel ROT/GELB/GRAU; `RISIKO_SCORE` absteigend, dann `VERTRAG_ID` |
| `L_Auslauf` | Ende, Tage bis Ende, Auslaufklasse, Entscheidungstermin, Tage, Entscheidungsklasse, Verlängerungsbedarf, „Verlängerung vermutlich“, Forecast/Budget, Trend | siehe unten; `ENDE` aufsteigend, dann `VERTRAG_ID` |
| `L_ImportHistorie` | alle Spalten von `tbl_Import` und Zuordnungsquote (Stunden zugeordnet / gesamt) | neueste zuerst |

Regeln `L_Auslauf` (Managementfragen 7 und 8):
- Nur Status AKTIV oder ENTWURF mit Start und Ende (wie die Ampelindikatoren Laufzeit/Entscheidung).
- Auslaufklasse „bis 30/60/90 Tage“ für `0 ≤ ENDE − D ≤ 30/60/90`.
- Entscheidungsklasse „überfällig“ (`ENTSCHEIDUNG_BIS < D`) oder „bis 30/60/90 Tage“, nur wenn
  `VERL_BEDARF ≠ NEIN` und der Vertrag nach `D` endet.
- Aufgenommen wird ein Vertrag mit Auslauf- oder Entscheidungsklasse.
- **Verlängerung vermutlich** = Entscheidung steht an **und** (`FC_PT_ENDE/BUDGET_PT ≥ q` oder
  `FC_EUR_ENDE/BUDGET_EUR ≥ q` oder Trend STEIGEND oder `VERL_BEDARF = JA`), `q` = Parameter
  `VERL_HINWEIS_FC_QUOTE` (0,9). *Begründung:* Heuristik „Leistung wird weiter gebraucht“ aus 16.2/8; die
  Quote ist konfigurierbar, weil sie mit echten Daten zu prüfen ist.

Darstellung: Ampelspalten zeigen Symbol und Text (● Rot, ▲ Gelb, ■ Grau, ○ Grün) und sind über bedingte
Formatierung eingefärbt – das bleibt beim Sortieren und Filtern erhalten. Raten mit 4 Nachkommastellen,
Restreichweite über 60 Monate als „> 60“ (Zahlenformat, der Wert bleibt sortierbar). Doppelklick in
`L_Risiken` und `L_Auslauf` öffnet den Vertrag.
*Abweichung zum Konzept:* Kein `clsListService`; die Listen schreibt das Modul `modListen`.

## 16.9 Umsetzung Phase 8a – Management-Dashboard

`modDashboard` baut `DB_Management` beim Build auf (Layout, Formeln, Namen, Diagramme, Druckbereich);
erneut per `Alt+F8` → `Admin_DashboardsNeuAufbauen`. Alle Werte sind **Formeln** (`FILTER`, `SORTBY`, `TAKE`,
`HSTACK`, `XLOOKUP`, `MAP`/`LAMBDA`) auf `tbl_Kennzahl`, `tbl_MA_Kennzahl`, `tbl_Projekt_Kennzahl`, `tbl_Snapshot`,
`tbl_Import` und `tbl_Vertrag` – nach jeder Neuberechnung automatisch aktuell, ohne Makros lesbar (Excel im Browser).
Spezifikation: `tools/reference_dashboard.py` → `tests/golden/dashboard.csv`; Test `modTest_Dashboard` läuft mit
`Test_Handtest` in einer Kopie der Mappe (lädt die Testdaten in die Tabellen und vergleicht die Formelergebnisse
für fünf Filtereinstellungen).

- **Filter** (Dropdowns, leer = alle): Vertragsart, Verantwortlicher – `VERTRAGSVERANTW` des Vertrags, sonst
  Verantwortlicher des Projekts (Hilfsspalte `DB_M_H_VERANTW`; vorher nur Projekt, dadurch bei Projekten ohne
  Verantwortlichen leer), Lieferant. Eine Hilfsspalte berechnet die Filtermaske je Kennzahlzeile (Name `DB_M_MASKE`).
- **Kopf:** Datenstand, CATS-Zuordnungsquote und Datum des letzten CATS-Imports.
- **Kacheln:** aktive Verträge; rot/gelb/grau; Mitarbeiter mit kritischen Verträgen (ohne Filter);
  Budgetverbrauch EUR und budgetgewichteter Zeitfortschritt; Forecast gesamt in % des Budgets; erwartete
  Mehrkosten. Budgetkennzahlen über **aktive Verträge mit Budget**; Forecast = `FC_EUR_ENDE`, sonst Ist.
- **Termine:** Entscheidungen überfällig / bis 30 / 31–60 / 61–90 Tage und Auslauf bis 30 / 31–60 / 61–90 Tage,
  Regeln wie `L_Auslauf` (16.8).
- **Toplisten:** Top 10 Risiken (Score, dann ID), Top 5 Forecast-Veränderung ggü. Vormonat (|Δ| `FC_DELTA_EUR_1M`),
  Top 5 Kosten (`FC_EUR_ENDE`).
- **Diagramme:** Ampelverteilung je Vertragsart (gestapelte Balken), Budget und Forecast je Projekt, Prognoseverlauf
  gesamt (Summe `FC_EUR_ENDE` und Budget je Snapshot; ohne Filter, da Snapshots keine Vertragsattribute tragen).
  Die Diagrammdaten stehen in ausgeblendeten Hilfsspalten (P–AI) als Überlaufbereiche mit Namen `DB_M_C_*`.
- **PDF:** Startseite „Dashboard als PDF“ → `Export\DB_Management_<Datenstand>.pdf` neben der Arbeitsmappe
  (A4 quer, eine Seite breit).
Navigation: Listen (`L_`, Zeile 3) und Dashboards (oben rechts) haben eine Schaltfläche „« Startseite“
(`modUI.EnsureNavButtons`, beim Build und beim Neuaufbau der Dashboards).
*Abweichung zum Konzept:* Die Filter wirken nicht auf die Kachel „MA mit krit. Verträgen“ und den Prognoseverlauf.
Phase 8b: Projekt-, Mitarbeiter- und Vertrags-Dashboard.

## 16.10 Umsetzung Phase 8b – Vertrags- und Projekt-Dashboard

Beide Dashboards baut `modDashboard` beim Build auf; Auswahl per Dropdown in C3 (Namen `DB_V_SEL`, `DB_P_SEL`,
bleibt beim Neuaufbau erhalten) oder per **Drilldown**: Doppelklick auf eine Vertrags- oder Projekt-ID in einem
Dashboard sowie auf eine Zeile in `L_Risiken`/`L_Auslauf` öffnet das passende Dashboard mit dieser Auswahl
(`L_Vertraege` öffnet weiterhin die Maske; im Vertrags-Dashboard führt „Vertrag bearbeiten“ dorthin).
Schaltflächen oben rechts: „Als PDF“ (Dateiname mit der Auswahl) und „« Startseite“.
Spezifikation: `tools/reference_dashboard.py` (Abschnitt Phase 8b), Test in `modTest_Dashboard`.

**`DB_Vertrag`:** Kopf (Bezeichnung, Datenstand, Ampel), Stammdaten (Nummern, Projekt, Lieferant, Art, Status,
Laufzeit, Verlängerungsoption/-bedarf, Kündigungsfrist, Entscheidungstermin, Projektleiter, Verantwortlicher,
Max PT/EUR, Mitarbeiter, Ampelbegründung), Kacheln (Verbrauch PT/EUR, Zeitfortschritt mit Burn-Index und Soll,
Rest, Forecast, Reichweite mit Restreichweite und Rate), Diagramme, Forecast-Details mit aktiven Anpassungen,
Ampel je Indikator (`tbl_Ampel_Detail`), Tagessätze, Maßnahmen, letzte 10 Änderungen (`tbl_Aenderung`).
- *Burn-up* (PT kumuliert je Monatsende aus `tbl_Forecast_Monat`): Ist; Forecast ab dem letzten Ist-Monat;
  Korridor min/max als Linien, linear zwischen Ist und `FC_PT_MIN`/`FC_PT_MAX` im Verhältnis des kumulierten
  Forecasts; Budget; Max PT; Soll linear über Kalendertage der Laufzeit.
- *Monatsverbrauch:* Ist- und Forecast-PT je Monat. *Prognoseverlauf:* `FC_PT_ENDE` und Budget PT je Snapshot.
- *Abweichungen zum Konzept:* Korridor als Linien statt Fläche; keine senkrechten Markierungen für Datenstand und
  Entscheidungstermin (die Werte stehen im Kopf); im Monatsverbrauch keine Rate-je-Arbeitstag-Linie (Arbeitstage je
  Monat liegen nicht als Tabelle vor). Soll im Burn-up linear über Kalendertage (die Kennzahl `SOLL_PT` rechnet mit
  Arbeitstagen und Auslastung).

**`DB_Projekt`:** Kopf (Name, Datenstand, Projektampel, Verantwortlicher, Begründung), Kacheln (Projektbudget mit
Abdeckung durch Verträge, Summe Vertragsbudgets, Ist, Forecast mit Mehrkosten, rot/gelb/grau, Exposure),
*Budgetübersicht* (gestapelt: Ist | Forecast-Rest | Rest bis Budget bzw. Überschreitung; Budget = Projektbudget,
sonst Summe Vertragsbudgets), *Verlauf* (Ist und Forecast kumuliert in EUR je Monat über alle Projektverträge,
Summe Vertragsbudgets als Linie) und die Verträge des Projekts nach Risiko-Score (mit Exposure).
*Abweichung:* Risiko- und Vertragsliste sind zusammengelegt; Maßnahmen erscheinen im Vertrags-Dashboard.

## 16.11 Umsetzung Phase 8c – Mitarbeiter-Dashboard

`DB_Mitarbeiter`: Auswahl „Name (MA_ID)“ per Dropdown (aus `tbl_MA_Kennzahl`) oder nur die MA_ID. Kopf mit Name,
Datenstand, Ampel; Stammdaten (Art, OE, Kostenstelle, Lieferant, Ein-/Austritt, Personalnummer, Status,
CATS-relevant, Ampelbegründung); Kacheln (aktive Verträge und rote, Ist PT/EUR, Forecast PT/EUR, Auslastung der
letzten 3 Monate, kumulierte Einsatzdauer = größter Messwert des Indikators EINSATZDAUER der zugeordneten Verträge,
Ist-/Soll-Stunden im Monat des Datenstands); Diagramm Ist-Stunden (Säulen) und Soll-Stunden (Linie) der letzten
12 Monate aus `tbl_MA_Monat`; Liste der Zuordnungen (neueste zuerst, höchstens 12) mit Zeitraum, Auslastung,
Vertragsampel, Budget, Ist und Forecast; **Zeitleiste** über 11 Monate um den Datenstand (bedingte Formatierung),
an der Lücken und Überlappungen sofort sichtbar sind.
**Datenschutz:** Ist `INTERN_PERSONENBEZUG` = FALSCH, erscheinen interne Mitarbeiter nicht in der Auswahl, und eine
eingetippte interne ID zeigt keine Daten (Kap. 1.13).
Spezifikation: `tools/reference_dashboard.py` (dbm), Test `modTest_Dashboard` (3 Mitarbeiter, Datenschutz).
*Abweichung:* Zeitleiste 11 Monate statt aller Verträge über die gesamte Historie (Druckbreite A4 quer).

## 16.12 Jahresziele in den Dashboards (Pilot-Erkenntnis 02.12.2026)
- **Management-Dashboard, Zeile 12:** „Jahresziele <Jahr>“ über die gefilterten Verträge mit Ziel: Σ Ziel PT,
  Σ Forecast PT zum 31.12., Forecast/Ziel, Anzahl Verträge mit gelber/roter Ampel Unterverbrauch bzw. Überschreitung
  (`tbl_Ampel_Detail`).
- **Vertrags-Dashboard, Seite 3 (ab Zeile 92):** Diagramm „Jahresverlauf“ für das Kalenderjahr von D – Ist kumuliert
  (bis D), Ist + Forecast kumuliert (ab D), Jahresziel als Linie, lineares Soll (Ziel nach Kalendertagen der Laufzeit
  im Jahr); daneben im Text „Forecast 31.12.: x / y PT (z %)“. Die Tabelle je Kalenderjahr bleibt unten rechts auf
  Seite 2. Spezifikation `tools/reference_dashboard.py` (`DBV_JAHR`, `KPI … JZ_*`).

## 16.13 Nur Jahresziele je Person (Entscheidung 03.12.2026)
Jahresziele werden ausschließlich **je Mitarbeiter** gepflegt (ein Vertrag = eine Bestellposition = eine Person; eine
Person kann aber mehrere Verträge nacheinander oder parallel haben, Interne haben keinen). Die Vertrags-Jahresziele
(`tbl_Jahresziel`, Liste `L_Jahresziele`) bleiben technisch erhalten, sind aber nicht mehr auf der Startseite.
- **Vertrags-Dashboard:** Person des Vertrags = aktive Zuordnung mit spätestem Beginn (Name `DB_V_MA`). Kopf: „Jahresziel
  Person“ und „Hochrechnung 31.12.“; Seite 3: Ist bis Stichtag, Soll bis Stichtag, Vorsprung/Rückstand, nötige PT/AT,
  letzter Buchungstag und Diagramm Jahresverlauf aus `tbl_MA_Jahr_Monat` (Ist kumuliert, Hochrechnung, Ziel, Soll).
  Button „Jahresziele“ öffnet die Ziele dieser Person. Die Tabelle je Kalenderjahr zeigt Ist und Forecast des Vertrags.
- **Management-Dashboard, Zeile 12:** „Jahresziele Mitarbeiter <Jahr>“ über alle Personen mit Ziel (nicht gefiltert):
  Σ Ziel, Σ Hochrechnung, Quote, Anzahl gelb/rot unter bzw. über dem Ziel.
