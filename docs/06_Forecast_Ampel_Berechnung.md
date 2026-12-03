# Teil F – Forecastmodell, Ampellogik, Berechnungslogik

Kapitel 13, 14 und 15. Die Reihenfolge im Dokument folgt der Aufgabenstellung; fachlich baut
Kapitel 13 auf den Grundgrößen aus Kapitel 15 auf.

---

## 13. Forecastmodell

### 13.1 Anforderungen an das Modell (realer Kontext)

1. **Erklärbar** – ein Projektleiter muss die Zahl in zwei Sätzen nachvollziehen können.
   Ein nicht erklärbarer Forecast wird ignoriert oder angezweifelt.
2. **Robust bei kurzen Reihen** – viele Verträge laufen 6–12 Monate; Statistik mit 24+ Datenpunkten
   (ARIMA, Holt-Winters) ist nicht anwendbar.
3. **Arbeitstag-basiert** – Feiertage und Monatslängen dürfen keine Scheinschwankungen erzeugen.
4. **Fachwissen integrierbar** – manuelle Overrides mit Begründung.
5. **Unsicherheit sichtbar** – Korridor statt Scheingenauigkeit.

### 13.2 Bewertete Methoden

| Methode | Beschreibung | Stärke | Schwäche | Einsatz |
|---|---|---|---|---|
| M1 Plan (linear) | Budget gleichmäßig über Arbeitstage bzw. geplante Auslastung | Ohne Ist-Daten verfügbar | Ignoriert Realität | Fallback / Blending für junge Verträge |
| M2 Gesamtdurchschnitt | Ø-Rate seit Start | Stabil | Reagiert träge auf Änderungen (MA-Wechsel, Teilzeit) | Komponente |
| M3 Letzte 3 Monate | Run-Rate L3M | Aktuell | Urlaubsmonate verzerren | Komponente |
| M4 Letzte 6 Monate | Run-Rate L6M | Kompromiss | | Komponente |
| **M5 Gewichtet** | 0,5·L3M + 0,3·L6M + 0,2·Gesamt (konfigurierbar) | Aktuell **und** stabil, erklärbar | Gewichte sind Erfahrungswerte | **Standard** |
| M6 Exponentielle Glättung | EWMA mit α | Mathematisch elegant | Schwer erklärbar, ähnlich M5 | Nicht nötig – M5 ist eine diskrete EWMA-Annäherung |
| M7 Lineare Regression/Holt (Trend) | Trend extrapolieren | Erkennt Hochlauf | Extrapoliert Ausreißer in absurde Werte bei kurzen Reihen | Nur für **Trendanzeige**, nicht für Forecast |
| M8 Saisonalität | Monatsindex aus Portfolio-Historie | Bildet Urlaubs-/Jahresendeffekte ab | Braucht ≥ 12 Monate Portfolio-Daten | V1: optional (manuelle Faktoren), V2: berechnet |

**Entscheidung:** M5 mit Plan-Blending (M1) für junge Verträge, optional saisonbereinigt (M8),
Korridor aus M2–M4, Override hat Vorrang.

### 13.3 Notation

| Symbol | Bedeutung |
|---|---|
| `D` | Datenstand (Ende des letzten vollständig importierten Monats) |
| `AT(m)` | Arbeitstage des Monats `m` innerhalb der Vertragslaufzeit (Feiertagsfaktoren berücksichtigt) |
| `PT(m)` | Zugeordnete PT im Monat `m` |
| `S(k)` | Saisonfaktor des Kalendermonats `k` (1 = neutral) |
| `n` | Anzahl abgeschlossener Monate mit Laufzeit bis `D` |
| `W3, W6, Wg` | Fenster: letzte 3 / letzte 6 / alle abgeschlossenen Monate |

### 13.4 Schritt 1 – Saisonbereinigte Raten

Rate je Fenster (PT je **saisonbereinigtem** Arbeitstag):

```
r(W) = Σ PT(m)  /  Σ ( AT(m) · S(kalendermonat(m)) )      für m ∈ W, AT(m) > 0
```

*Warum bereinigen?* Wenn die letzten 3 Monate Juli–September sind (Urlaub), ist die Rate niedrig.
Ohne Bereinigung würde diese niedrige Rate auf Oktober–Dezember übertragen **und** dort noch einmal
mit einem niedrigen Dezember-Faktor multipliziert – der Saisoneffekt würde doppelt gezählt.
Bei deaktivierter Saisonalität ist `S ≡ 1`.

Falls `n < 6`: `r6 := rg`; falls `n < 3`: `r3 := rg`.

### 13.5 Schritt 2 – Ist-Rate und Plan-Blending

```
r_ist  = w3·r3 + w6·r6 + wg·rg                (w3+w6+wg = 1; Default 0,5/0,3/0,2)

r_plan = Σ Auslastung_i der aktiven Zuordnungen am D   (PT/Arbeitstag)
         falls nicht gepflegt: BUDGET_PT / LAUFZEIT_AT

α      = min(1 ; n / FC_MIN_MONATE_IST)        (Default 3)

r_fc   = α · r_ist + (1 − α) · r_plan
```

*Begründung Blending:* Im ersten Monat ist die Ist-Rate oft verzerrt (Einarbeitung, Start
mitten im Monat). Das Blending sorgt für einen weichen Übergang vom Plan zur Realität statt eines Sprungs.

### 13.6 Schritt 3 – Effektives Leistungsende

```
Ende_eff = min( Vertragsende,
                Override ENDE_EINSATZ (falls vorhanden),
                max(GueltigBis aller Zuordnungen, begrenzt durch Austritt des MA) )
```
*Begründung:* Wenn der einzige zugeordnete Externe am 31.03. ausscheidet, der Vertrag aber bis 30.06.
läuft, darf der Forecast nach dem 31.03. keine Leistung mehr annehmen – das ist ein realer
Unterausschöpfungsfall. Ist keine Zuordnung gepflegt, gilt das Vertragsende (und der Indikator
Datenqualität meldet die fehlende Zuordnung).

### 13.7 Schritt 4 – Monatsweiser Forecast

```
für jeden Monat m von (D+1) bis Ende_eff:
    FC_PT(m)  = r_fc · AT_rest(m) · S(kalendermonat(m))
    FC_EUR(m) = FC_PT(m) · Tagessatz(m)          (gültige Kondition; letzte bekannte, wenn keine)

FC_PT_ENDE  = IST_PT  + Σ FC_PT(m)
FC_EUR_ENDE = IST_EUR + Σ FC_EUR(m)
```
`AT_rest(m)` zählt nur Arbeitstage nach `D` und bis `Ende_eff`.

Die Monatswerte werden für den Vertrags-Dashboard-Chart (Ist + Forecast kumuliert vs. Budgetlinie)
in `tbl_Forecast_Monat` (`VERTRAG_ID`, `PERIODE`, `FC_PT`, `FC_EUR`, `KUM_PT`, `KUM_EUR`) gespeichert.

### 13.8 Schritt 5 – Korridor (Unsicherheit)

```
r_min = min(r3, r6, rg) ;  r_max = max(r3, r6, rg)
FC_PT_MIN = IST_PT + r_min · Σ AT_rest(m)·S(m)
FC_PT_MAX = IST_PT + r_max · Σ AT_rest(m)·S(m)
```
Anzeige als „Forecast 312 PT (Spanne 290–341)“. *Begründung:* Management kann zwischen „knapp“ und
„sicher“ unterscheiden; ein Korridor, der das Budget einschließt, ist ein anderes Signal als einer,
der vollständig darüber liegt.

### 13.9 Schritt 6 – Reichweite

Kumuliere `IST_PT + FC_PT(m)` Monat für Monat; im Monat, in dem `BUDGET_PT` überschritten wird,
linear über die Arbeitstage interpolieren → `REICHWEITE_DATUM`. Wird das Budget bis `Ende_eff` nicht
erreicht: leer (Anzeige „reicht bis Vertragsende“). Analog für EUR; maßgeblich ist das frühere Datum.
Beantwortet Managementfrage 6.

### 13.10 Sonderfälle

| Fall | Behandlung | `FC_METHODE` |
|---|---|---|
| Vertrag noch nicht begonnen (`Start > D`) | `r_fc = r_plan`, IST = 0 | `PLAN` |
| Vertrag beendet (`Ende ≤ D`) | FC = IST | `IST` |
| `n = 0`, aber begonnen (Start im laufenden Monat) | `PLAN` | `PLAN` |
| Override `RATE` | `r_fc = Wert` | `OVERRIDE_RATE` |
| Override `END_PT` | `FC_PT_ENDE = Wert`, EUR mit Ø-Satz der Restlaufzeit | `OVERRIDE_PT` |
| Override abgelaufen | wird ignoriert + Hinweis in Ampelgrund | – |
| Keine Buchungen in W3, aber vorher schon | Rate wird klein → FC niedrig; Indikator Datenqualität prüft „keine Buchung im letzten Monat“ | `GEWICHTET` |

### 13.11 Saisonfaktoren berechnen (V2, manuell bereits in V1)

```
für jede Kombination (Vertrag, Monat m) der letzten 24 Monate mit AT(m) ≥ 10:
    q = (PT(m)/AT(m)) / rg_vertrag                 (relative Monatsleistung)
S_roh(k) = AT-gewichteter Mittelwert von q über alle Beobachtungen mit Kalendermonat k
S_norm(k) = S_roh(k) / Mittelwert(S_roh)           (Mittel = 1)
S(k) = 1 + λ · (S_norm(k) − 1)                     (Dämpfung λ, Default 0,5)
```
Nur aktiv, wenn ≥ 12 Kalendermonate mit je ≥ 20 Beobachtungen vorliegen; sonst `S ≡ 1`.
*Begründung Portfolio statt Vertrag:* Einzelverträge haben zu wenig Historie; Urlaubsmuster sind im
Unternehmen ähnlich. *Begründung Dämpfung:* Schützt vor Überanpassung an ein einzelnes Ausnahmejahr.

### 13.12 Trend, Budgettrend, Prognoseverlauf

- **Verbrauchstrend:** Lineare Regression (`WorksheetFunction.Slope`) über die monatlichen Raten
  `PT(m)/AT(m)` der letzten bis zu 6 abgeschlossenen Monate (mind. 3).
  Relative Steigung `= slope / Mittelwert`. `> +5 %/Monat` → `STEIGEND`, `< −5 %` → `FALLEND`, sonst `STABIL`
  (Schwellen konfigurierbar). Nur **Anzeige** – fließt nicht in den Forecast ein (siehe M7).
- **Budgettrend:** Veränderung `FC_EUR_ENDE` gegenüber vorherigem Snapshot und gegenüber Snapshot vor
  3 Monaten (absolut und %). „Der Forecast ist in 3 Monaten um 18 % gestiegen“ ist eines der stärksten
  Frühwarnsignale überhaupt.
- **Prognoseverlauf:** Zeitreihe aus `tbl_Snapshot` (FC_PT_ENDE, FC_EUR_ENDE, Budget) je Datenstand.

### 13.12a Jahresziele (Pilot-Erkenntnis 01.12.2026)
Verträge laufen oft über mehrere Jahre, für **jedes Kalenderjahr** ist aber eine Anzahl PT festgelegt, die in
diesem Jahr verbraucht werden soll; Reste verfallen zum Jahresende. Das Jahresziel wird **manuell** je Vertrag und
Jahr gepflegt (`tbl_Jahresziel`, Maske `frmJahresziel`, Vorschlag anteilig nach Arbeitstagen möglich). Die Summe der
Jahresziele muss nicht dem Budget entsprechen (Hinweis in der Maske).

Je Vertrag mit Laufzeit und je Kalenderjahr `y` der Laufzeit (`tbl_Jahr_Kennzahl`, Spezifikation
`tools/reference_calc.py`, Funktion `jahre`):

| Größe | Definition |
|---|---|
| `IST_PT` | Ist-Monatswerte mit Periode im Jahr `y` (bis zur Periode von `D`) |
| `FC_PT` | `IST_PT` + Forecast-Monatswerte (13.7) im Jahr `y` – Hochrechnung zum 31.12. bzw. Vertragsende |
| `ZIEL_PT` | gepflegtes Jahresziel (leer = keins) |
| `ABW_PT`, `QUOTE` | `FC_PT − ZIEL_PT`, `FC_PT / ZIEL_PT` |
| `REST_PT`, `REST_AT` | `ZIEL_PT − IST_PT`; Arbeitstage von max(D+1, Start, 01.01.) bis min(Ende, 31.12.) |
| `BEDARF_PT_AT` | `REST_PT / REST_AT` – nötige PT je Arbeitstag, um das Ziel genau zu erreichen |
| `STATUS` | `ABGESCHLOSSEN` (31.12. ≤ D), `GEPLANT` (01.01. > D), sonst `LAUFEND` |

Die Werte des Jahres von `D` stehen zusätzlich in `tbl_Kennzahl` (`JAHR`, `JAHR_ZIEL_PT`, `JAHR_IST_PT`,
`JAHR_FC_PT`, `JAHR_ABW_PT`, `JAHR_QUOTE`, `JAHR_BEDARF_PT_AT`) und speisen die Ampel (14.2), die Liste
`L_Jahresziele` und das Vertrags-Dashboard. Der Forecast selbst bleibt unverändert (Tempo aus dem Ist); das
Jahresziel ist der Maßstab, an dem er gemessen wird.

### 13.12b Jahresziele je Vertrag und Person, täglich (Entscheidung 03.12.2026)
Das Jahresziel hängt an **Vertrag + Person** (`tbl_Jahresziel`: `VERTRAG_ID`, `MA_ID`, `JAHR`, `ZIEL_PT`). Externe:
eine Person je Bestellposition – Ziel des Vertrags = Ziel der Person. Interne: ein selbst angelegter Vertrag mit
mehreren Personen, je Person ein Ziel; Ziel des Vertrags = Summe. Bei einem Folgevertrag hat jeder Vertrag sein
eigenes Ziel für seinen Teil des Jahres. Ausgewertet wird **täglich** zum **Stichtag S = letzter Buchungstag in
`tbl_CATS`** (höchstens heute), einschließlich des laufenden Monats. Ergebnis `tbl_MA_Jahr` je Vertrag und Person
(Spezifikation `tools/reference_calc.py`, Funktion `ma_jahr`):

| Größe | Definition |
|---|---|
| Zeitraum | max(01.01., Vertragsbeginn, Zuordnung ab, Eintritt) bis min(31.12., Vertragsende, Zuordnung bis, Austritt) |
| `IST_PT` | PT der CATS-Buchungen **der Person auf diesem Vertrag** im Jahr bis S |
| `RATE_PT_AT`, `RATE_4W_PT_AT` | Tempo seit Jahresbeginn: Ist / AT(Beginn … S); Tempo 4 Wochen: Ist(S−27 … S) / AT(max(Beginn, S−27) … S) |
| `FC_PT`, `FC_4W_PT` | Ist + Tempo × AT(S+1 … Ende) – beide Hochrechnungen werden angezeigt |
| `SOLL_BIS_PT`, `ABW_SOLL_PT` | Ziel × AT(Beginn … S) / AT(Beginn … Ende); Ist minus Soll (Vorsprung/Rückstand) |
| `QUOTE`, `QUOTE_4W`, `BEDARF_PT_AT` | Hochrechnung / Ziel; (Ziel − Ist) / AT(S+1 … Ende) |
| `OFFEN_PT` | offene (nicht zugeordnete) PT der Person im Jahr – zählen **nicht**, Hinweis zur Klärung |
| `AMPEL` | schlechteres Ergebnis beider Hochrechnungen nach `JAHRESZIEL_UNTER` / `JAHRESZIEL_UEBER` (gleich streng) |

Monatsverlauf `tbl_MA_Jahr_Monat` je Vertrag, Person und Monat: `IST_KUM` (bis min(Monatsende, S)), `FC_KUM`/`FC4_KUM`
(ab dem Monat von S), `SOLL_KUM`. Die Vertragsampel (`JAHRESZIEL_UEBER/UNTER`, Monatsende, Kap. 13.12a) rechnet mit der
Summe der Ziele des Vertrags. Interne entfallen bei `INTERN_PERSONENBEZUG` = nein. Altbestand (Ziele nur je Vertrag bzw.
nur je Person aus Version 0.20/0.21) übernimmt der Build (`modJahresziel.Migriere`), sofern eindeutig.

### 13.13 Forecastgüte (V2)
Je Snapshot wird der Ein-Monats-Forecast (`FC_PT(D+1)`) mit dem später importierten Ist verglichen →
MAPE je Vertrag/Portfolio. Ermöglicht eine **datenbasierte** Kalibrierung der Gewichte statt Bauchgefühl.

---

## 14. Ampellogik

### 14.1 Prinzip

- Mehrere **unabhängige Indikatoren** je Vertrag, jeder liefert `GRUEN`/`GELB`/`ROT`/`GRAU`/`n.a.`
  plus Begründungstext.
- **Gesamtampel = schlechteste Bewertung** (`ROT > GELB > GRUEN`).
- `GRAU` (Datenqualität) überschreibt nur `GRUEN` (→ „nicht bewertbar“); bei Gelb/Rot bleibt die Farbe
  und der Grund „Datenqualität eingeschränkt“ wird ergänzt.
  *Begründung:* Ein bekanntes Risiko darf nicht hinter einem Datenproblem verschwinden; ein grünes
  Signal auf schlechter Datenbasis aber auch nicht.
- Alle Schwellen in `tbl_Schwellwert`, je Indikator aktivierbar und optional je Vertragsart abweichend.
- Indikatoren werden nur auf Verträge mit Status `AKTIV` (bzw. `ENTWURF` für Laufzeit/Entscheidung)
  angewendet; abgeschlossene Verträge sind neutral.

### 14.2 Indikatoren (Default-Schwellen)

| Code | Messwert | Gelb | Rot | Begründung |
|---|---|---|---|---|
| `LAUFZEIT` | Kalendertage bis Vertragsende | ≤ 90 | ≤ 0 (Status noch aktiv) | Anforderung |
| `ENTSCHEIDUNG` | Tage bis Entscheidungstermin (nur wenn `VERL_BEDARF ≠ NEIN`) | ≤ 30 | ≤ 0 | Siehe 1.12 – eigentliches Steuerungssignal |
| `BUDGET_PT` | Verbrauch PT % | ≥ 80 % | ≥ 100 % | Anforderung |
| `BUDGET_EUR` | Verbrauch EUR % | ≥ 80 % | ≥ 100 % | Anforderung |
| `REST_PT` | Rest-PT | – | < 0 | Anforderung |
| `BURN_INDEX` | Verbrauch % / Zeit % (erst ab Zeit ≥ 10 %) | ≥ 1,10 | ≥ 1,25 | Siehe 1.10 |
| `FORECAST` | FC_PT_ENDE / BUDGET_PT bzw. EUR (schlechterer Wert) | > 100 % | > 110 % **oder** > MAX_PT/MAX_EUR | Anforderung („bis 10 %“ / „deutlich“) |
| `REICHWEITE` | Tage bis Budgeterschöpfung, wenn vor Vertragsende | > 60 | ≤ 60 | Frage 5/6 |
| `UNTERAUSSCHOEPFUNG` | FC / Budget (ab Zeit ≥ 25 %) | < 70 % | – | Siehe 1.11 |
| `JAHRESZIEL_UEBER` | `JAHR_QUOTE` = Forecast zum 31.12. / Jahresziel (nur mit Ziel) | > 102 % | > 110 % | Jahresziel wird überschritten (13.12a) |
| `JAHRESZIEL_UNTER` | `JAHR_QUOTE` (nur mit Ziel) | < 95 % | < 85 % | Rest des Jahresziels verfällt (13.12a) |
| `NACH_ENDE` | Stunden mit Datum nach Vertragsende | – | > 0 | Leistung ohne Vertrag = Compliance-/Zahlungsrisiko |
| `DATENQUALITAET` | Fehlender Tagessatz, keine Zuordnung, keine Buchung im letzten Monat (bei CATS-relevanten MA), offene Stunden der zugeordneten MA > 8 h | GRAU | – | Siehe V8 |
| `EINSATZDAUER` | Kumulierte Monate über `VORGAENGER_ID`-Kette (nur `EXTERN_ANUE`, optional für andere) | ≥ 15 | ≥ 18 | Siehe 1.14 |
| `KONDITION` | Budget_PT × Satz vs. Budget_EUR | Abw. > 5 % | – | Datenkonsistenz |

### 14.3 Begründungstexte
Je Indikator ein Template, z. B.:
`FORECAST`: „Forecast {FC_PT:0} PT = {PCT:0%} des Budgets ({ABW:+0} PT, {EUR:+#,##0 €})“.
`ENTSCHEIDUNG`: „Verlängerungsentscheidung fällig am {DATUM} ({TAGE} Tage)“.
Gesamtgrund = Texte der gelb/roten Indikatoren, rot zuerst.

### 14.4 Verdichtete Ampeln

| Ebene | Regel |
|---|---|
| **Mitarbeiter** | Schlechteste Ampel seiner aktiven Verträge; zusätzlich Indikator `UEBERBUCHUNG`: Σ geplante Auslastung > 100 % (Gelb) / > 120 % (Rot). *Datenschutzschalter:* bei `INTERN_PERSONENBEZUG = FALSCH` keine MA-Ampel für Interne |
| **Projekt** | Schlechteste Vertragsampel **und** Indikator `PROJEKTBUDGET`: Σ FC_EUR aller Verträge / Projektbudget > 100 % Gelb, > 110 % Rot |

### 14.5 Risiko-Score (für Ranking, Fragen 10–12)

```
EXPOSURE_EUR = max(0; FC_EUR_ENDE − BUDGET_EUR)                       (erwartete Mehrkosten)
             + (falls ENTSCHEIDUNG rot und VERL_BEDARF = JA) Ø-Monatskosten    (Versorgungsrisiko)

RISIKO_SCORE = AMPEL_WERT · 1.000.000 + EXPOSURE_EUR
```
Sortierung zuerst nach Ampel, innerhalb nach finanzieller Wirkung. *Begründung:* Punktesysteme
(„rot = 3 Punkte“) sind schwer zu interpretieren; Euro versteht jeder Entscheider.
Projekt-Risiko = Σ EXPOSURE_EUR der Verträge + Anzahl roter Verträge als Sekundärschlüssel.

### 14.5a Umsetzung Phase 7a – präzisierte Regeln

Spezifikation: `tools/reference_ampel.py` (Golden File `tests/golden/ampel.csv`), VBA: `modAmpel`.

- **Bezugstag** aller Tagesangaben (Laufzeit, Entscheidung, Reichweite) ist der Datenstand `D` – damit sind
  Ergebnisse reproduzierbar und passen zu Ist und Forecast.
- **Schwellen** aus `tbl_Schwellwert`: Zeile mit `GILT_FUER_ART` = Vertragsart vor der allgemeinen; `AKTIV = FALSCH`
  → Indikator n. a. Bewertung: Rot vor Gelb, jeweils „Messwert RICHTUNG Schwelle“; leere Schwelle = Stufe aus.
- **Messwerte:** `FORECAST` = höhere Quote aus PT und EUR (Rot zusätzlich über `MAX_PT`/`MAX_EUR`);
  `REICHWEITE` nur bei Erschöpfung vor Vertragsende; `UNTERAUSSCHOEPFUNG` = FC-PT/Budget-PT ab
  `UNTERAUSSCH_MIN_ZEIT_PCT`; `NACH_ENDE` = Stunden in Monaten **nach dem Monat** des Vertragsendes (Monatswerte;
  Buchungen im Endmonat nach dem Endtag erkennt erst eine tagesgenaue Prüfung, V2); `KONDITION` mit dem Tagessatz
  am Vertragsbeginn; `EINSATZDAUER` = Tage/30,4375 vom Start des ältesten Vorgängers.
- **Datenqualität (GRAU):** kein Tagessatz; keine aktive Zuordnung; keine Buchung im Monat von `D`, obwohl ein
  CATS-relevanter MA am `D` zugeordnet ist; offene Stunden der zugeordneten MA im Vertragszeitraum > 8 h.
- **Anwendbarkeit:** `AKTIV` alle Indikatoren, `ENTWURF` nur Laufzeit und Entscheidung, sonst keine (Ampel `NA`).
- **Werte:** ROT 3, GELB 2, GRAU 1, GRÜN/NA 0; `RISIKO_SCORE` = Wert × 1.000.000 + Exposure.
- **Mitarbeiter:** Verträge mit aktiver Zuordnung, die am `D` laufen; `UEBERBUCHUNG` = Summe der gepflegten
  Auslastungen dieser Zuordnungen. **Projekt:** alle berechneten Verträge des Projekts; `PROJEKTBUDGET` =
  Summe Forecast-EUR / Projektbudget.
- **Abweichungen zur Referenz bewusst klein gehalten:** Die Buchungsprüfung im Monat von `D` nutzt die Monatssumme
  (Plus- und Minusbuchungen, die sich aufheben, gelten als „keine Buchung“); „kein Tagessatz“ zählt nur
  Konditionen mit gültigem Datum und Satz.
- **Begründung:** Texte der roten, dann gelben Indikatoren (Vorlagen `AMP_*` in `texte.csv`, für überschrittene Termine eigene Vorlagen), Datenqualität am Ende;
  höchstens 2.000 Zeichen (Projekte mit vielen Verträgen).
  Je Indikator eine Zeile in `tbl_Ampel_Detail` mit Messwert, Schwellen, Ergebnis und Text.

### 14.6 Hysterese (V2)
Wechsel von Rot zurück auf Gelb erst bei Unterschreiten der Schwelle um 2 Prozentpunkte, um
„Flackern“ zwischen Monaten zu vermeiden.

---

## 15. Berechnungslogik

### 15.1 Grundgrößen je Vertrag (Datenstand `D`)

| Kennzahl | Formel |
|---|---|
| `LAUFZEIT_AT` | Arbeitstage(Start, Ende) |
| `VERGANGEN_AT` | Arbeitstage(Start, min(D, Ende)), ≥ 0 |
| `REST_AT` | Arbeitstage(max(D+1, Start), Ende), ≥ 0 |
| `REST_KT` | Ende − D (Kalendertage, darf negativ sein) |
| `ZEIT_PCT` | VERGANGEN_AT / LAUFZEIT_AT |
| `IST_PT` | Σ PT aller zugeordneten Buchungen mit Datum ≤ D (inkl. nach Vertragsende → separat ausgewiesen) |
| `IST_EUR` | Σ (PT × Tagessatz am Buchungsdatum) |
| `VERBRAUCH_PT_PCT` | IST_PT / BUDGET_PT |
| `VERBRAUCH_EUR_PCT` | IST_EUR / BUDGET_EUR |
| `REST_PT` | BUDGET_PT − IST_PT |
| `REST_EUR` | BUDGET_EUR − IST_EUR |
| `SOLL_PT` | BUDGET_PT × ZEIT_PCT (bzw. Σ Auslastung × AT, wenn gepflegt) |
| `BURN_INDEX` | VERBRAUCH_PT_PCT / ZEIT_PCT (nur ZEIT_PCT ≥ 10 %) |
| `AVG_PT_MONAT` | IST_PT (abgeschl. Monate) / n |
| `AVG_EUR_MONAT` | analog |
| `ENTSCHEIDUNG_BIS` | Ende − KUEND_FRIST_TAGE − BESCHAFF_VORLAUF_TAGE |
| `RATE_3M/6M/GES/FC`, `FC_*`, `REICHWEITE_DATUM`, `TREND` | siehe Kap. 13 |
| `FC_ABW_PT` | FC_PT_ENDE − BUDGET_PT |
| `FC_ABW_EUR` | FC_EUR_ENDE − BUDGET_EUR |
| `FC_ABW_PCT` | FC_ABW_EUR / BUDGET_EUR |
| `MEHRKOSTEN_EUR` | max(0; FC_ABW_EUR) |
| `PT_UEBERSCHREITUNG` | max(0; FC_PT_ENDE − BUDGET_PT) |
| `RESTREICHWEITE_MONATE` | REST_PT / (RATE_FC × Ø AT je Monat) |

Division durch 0 → Ergebnis leer (nicht 0!) und `DATENQUALITAET` meldet fehlendes Budget.
*Begründung:* 0 % Verbrauch bei Budget 0 wäre grün und falsch.

### 15.2 Arbeitstage

```
Arbeitstage(von, bis) = Σ über Tage d in [von, bis], Mo–Fr:  1 − Feiertagsfaktor(d)
```
Feiertage gemäß `BUNDESLAND` (+ `ALLE`). Implementiert mit vorberechnetem Tages-Array je Jahr im
Speicher (Index = Datum − Jahresanfang) → O(1) je Tag, schnell für tausende Aufrufe.

### 15.3 Bewertung (EUR)
Tagessatz am Buchungsdatum aus `tbl_Kondition`; Buchung ohne gültige Kondition → letzte vorherige
Kondition + Datenqualitätshinweis; gar keine Kondition → EUR leer + GRAU.

### 15.4 Aggregationen

| Ebene | Kennzahlen |
|---|---|
| Mitarbeiter | Anzahl aktive Verträge, Σ IST_PT, Σ FC_PT, **Auslastung** = Σ Ist-PT (letzte 3 Monate) / Σ Soll-PT laut Zuordnung (Auslastung × AT), schlechteste Ampel |
| Projekt | Σ BUDGET, Σ IST, Σ FC, Σ MEHRKOSTEN, Anzahl Verträge je Ampelfarbe, Projektbudget-Abdeckung |
| Gesamt | wie Projekt, plus Anzahl auslaufend 30/60/90, Anzahl fällige Entscheidungen, Zuordnungsquote CATS |

### 15.5 Zeitreihen für Charts
- `tbl_CATS_Monat` (Ist je Monat), `tbl_Forecast_Monat` (Forecast je Monat), `tbl_Snapshot` (Prognoseverlauf).
- Kumulierte Reihen werden in VBA berechnet und mit in die Tabellen geschrieben (keine Matrixformeln
  in Charts nötig).

### 15.6 Validierung der Berechnung
Eine **Referenzimplementierung in Python** (im Repo, nur für Entwicklung) berechnet aus synthetischen
Testdaten erwartete Ergebnisse („Golden Files“). VBA-Tests vergleichen dagegen auf 1e-6.
*Begründung:* Zwei unabhängige Implementierungen derselben Spezifikation finden Spezifikations- und
Rechenfehler, die Code-Review allein nicht findet; und Claude Code kann Python im Container ausführen,
VBA nicht (Kap. 20).

### 15.7 Umsetzung Phase 6a – präzisierte Regeln

Spezifikation und Erwartungswerte: `tools/reference_calc.py` (Golden File `tests/golden/calc_kennzahlen.csv`,
Szenarien in `tools/testdata_calc.py`), VBA: `modCalc`.

- **Datenstand `D` ist immer ein Monatsende**, weil Raten, Fenster und Ist monatsweise aus `tbl_CATS_Monat`
  kommen. Ermittlung: `DATENSTAND_MANUELL` (S_Config) → dessen Monatsende; sonst Ende des letzten vollständig
  importierten CATS-Monats (Ende des Importzeitraums, falls Monatsende, sonst Vormonat), höchstens Ende des
  Vormonats von heute; ohne CATS-Import Ende des Vormonats.
- **Berechnet** werden alle Verträge außer gelöschten und `STORNIERT` – auch Entwürfe, weil importierte
  Verträge zunächst Entwürfe sind. Ohne Start/Ende bleiben die Zeitkennzahlen leer.
- **Abgeschlossene Monate** sind die Monate bis `D` mit Arbeitstagen innerhalb der Laufzeit (`n`). Ist-PT
  außerhalb der Laufzeit zählt in `IST_PT`, aber nicht in den Raten (dort ist `AT = 0`).
- **`AVG_PT_MONAT`** = Ist-PT in den abgeschlossenen Monaten / `n`.
- **Trend** wie 13.12; bei Mittelwert 0 `STABIL` ohne Steigung.
- **`SOLL_PT`** aus Auslastung × Arbeitstage nur über aktive Zuordnungen mit gepflegter Auslastung.
- **Mitarbeiter:** alle mit aktiver Zuordnung oder Ist auf berechneten Verträgen. Auslastung = Ist-PT der letzten
  3 Monate auf Verträgen mit gepflegter Auslastung / Soll-PT (Auslastung × Arbeitstage im Fenster); ohne Soll leer.
  Der Datenschutzschalter `INTERN_PERSONENBEZUG` wirkt ab Phase 7 (Listen/Dashboards).
- **Projekte:** alle aus `tbl_Projekt` und die der berechneten Verträge.
- **Ist-Monatsreihe** `tbl_Forecast_Monat` (`TYP = IST`): jeder Monat von Start bis `D` und jeder Monat mit Buchungen,
  kumuliert, mit Budgetlinie. Forecast-Zeilen (`TYP = FC`) folgen in 6b.
- **Neuberechnung:** Startseite „Kennzahlen berechnen“ sowie automatisch nach FLM- und CATS-Import und nach
  „CATS neu zuordnen“. Die Ergebnistabellen werden vollständig neu geschrieben.
- **Konfiguration** wird bei jeder Neuberechnung und bei „CATS neu zuordnen“ neu gelesen; Änderungen in
  `S_Config` wirken ohne Neustart. Nach einem Import wird erst die Importhistorie geschrieben, dann
  berechnet (der Datenstand hängt vom Importzeitraum ab).
- **Bewusst einfache Lesarten (prüfen mit echten Daten):** `SOLL_PT` – hat ein Vertrag teils Zuordnungen mit,
  teils ohne Auslastung, zählen nur die gepflegten; der Datenstand folgt dem spätesten Importzeitraum, auch wenn
  davor ein Monat fehlt; Ist nach Vertragsende steckt in `IST_PT` und wird ab Phase 7 als Datenqualitätshinweis
  ausgewiesen; die MA-Auslastung zählt Ist der letzten 3 Monate auf Verträgen mit gepflegter Auslastung.

### 15.8 Umsetzung Phase 6b – Forecast, präzisierte Regeln

Spezifikation: `forecast()` und `budgettrend()` in `tools/reference_calc.py` (23 Szenarien, Saison aus/an).

- **Overrides** (`tbl_ForecastOverride`, Pflege in `frmForecastOverride`) wirken, solange `GUELTIG_BIS` ≥ Datenstand;
  je Vertrag und Art ist höchstens eine nicht abgelaufene Anpassung erlaubt. Abgelaufene bleiben zur Historie stehen.
- **`r_plan`** = Summe der gepflegten Auslastungen der aktiven Zuordnungen am Stichtag max(D+1, Start), sonst
  `BUDGET_PT / LAUFZEIT_AT`, sonst 0. **Blending** wie 13.5; Gewichte und `FC_MIN_MONATE_IST` aus S_Config.
- **Effektives Ende** (`ENDE_EFF`, neue Spalte): min(Vertragsende, Override `ENDE_EINSATZ`, spätestes Ende der aktiven
  Zuordnungen begrenzt durch den Austritt des MA); ohne aktive Zuordnung das Vertragsende.
- **Monatsforecast:** Tagessatz am ersten gezählten Tag des Monats (gültige Kondition, sonst die zuletzt begonnene,
  sonst die erste). Ein Satzwechsel mitten im Monat wirkt daher ab dem Folgemonat. Ohne jede Kondition bleibt
  der EUR-Forecast leer (Datenqualität in Phase 7).
- **`END_PT`-Override:** Der Rest `max(0; Wert − Ist)` wird nach Arbeitstagen × Saisonfaktor auf die Restmonate
  verteilt; `RATE_FC` zeigt die daraus folgende Rate, der Korridor ist der Forecast selbst.
- **Korridor:** min/max über die Forecastrate und die Ist-Raten 3M/6M/gesamt (vor Vertragsbeginn nur die
  Forecastrate), damit der Forecast immer im Korridor liegt.
- **Reichweite:** Ist bereits über Budget → Datenstand; sonst Interpolation über die Arbeitstage im Monat der
  Überschreitung; das frühere Datum aus PT und EUR. **Restreichweite** = max(0; REST_PT) / (RATE_FC × Ø AT je
  Laufzeitmonat).
- **Budgettrend** (neue Spalten `FC_DELTA_*`): Forecast-EUR gegenüber dem letzten Snapshot vor D und dem Snapshot
  ≤ Monatsende 3 Monate vor D. **Snapshots** werden bei jeder Neuberechnung je Datenstand ersetzt.
- **Mitarbeiter-Forecast:** Ist + Anteil am Rest-Forecast der Verträge mit aktiver Zuordnung am Stichtag (nach
  Auslastung, wenn bei allen gepflegt, sonst gleich). **Projekt:** Summe Forecast-EUR und Mehrkosten.
- **Performance (17.3-4):** `Test_Performance` erzeugt 1.500 Verträge und 150.000 Buchungen im Speicher und misst
  Zuordnung, Verdichtung und Berechnung (Grenze 30 s, ohne Schreiben der Tabellen).
