# Teil D – Definition aller UserForms

Kapitel 10.

## 10.1 Gestaltungsgrundsätze

| Grundsatz | Begründung |
|---|---|
| Formulare **schreiben** nie direkt in Blätter, sondern rufen `clsMaintenanceService` | Validierung, Audit und Änderungsprotokoll an genau einer Stelle |
| SAP-Felder (Quelle `S`) sind in Formularen **gesperrt** (grau) mit Tooltip „Wird aus SAP importiert“ | Feldhoheit V1 |
| Validierung in zwei Stufen: sofort (Feldformat, beim Verlassen) und beim Speichern (fachliche Regeln, Gesamtliste aller Fehler) | Nutzer sieht alle Fehler auf einmal statt nacheinander |
| Pflichtfelder mit `*` und gelbem Hintergrund | |
| Datumseingabe als Textfeld mit Parser (`TT.MM.JJJJ`, `T.M.JJ`, `+30` = heute + 30 Tage) | Es gibt kein stabiles Datums-Steuerelement in 64-bit-Office ohne Zusatz-OCX (MSCOMCT2 ist nicht installiert) |
| Auswahllisten (ComboBox) aus Stammdaten, `MatchRequired = True` | Keine Tippfehler-Schlüssel |
| ListBoxen werden per `.List = Array` befüllt (nicht `AddItem`) | Mehr als 10 Spalten möglich, schneller |
| Einheitliche Tastaturbedienung: Enter = Weiter/Speichern, Esc = Abbrechen, Tab-Reihenfolge gepflegt | |
| Formulargröße max. ca. 900 × 600 pt, keine Abhängigkeit von Bildschirmauflösung | DPI-Skalierungsprobleme bei UserForms auf Notebooks/Docking |
| Formulare sind **modal** | Verhindert parallele Änderungen am Datenbestand während eines Vorgangs |
| Jedes Formular hat eine öffentliche `Show…`-Funktion in einem Modul, die Rückgabewert liefert | Entkopplung, testbar |

## 10.2 Übersicht

| Formular | Zweck | Rolle |
|---|---|---|
| `frmSuche` | Globale Suche | alle |
| `frmMitarbeiter` | Mitarbeiter-Assistent / Bearbeiten | PFLEGE |
| `frmVertrag` | Vertragsassistent / Bearbeiten | PFLEGE |
| `frmProjekt` | Projekt anlegen/bearbeiten inkl. Kontierungsmuster | PFLEGE |
| `frmZuordnung` | MA ↔ Vertrag zuordnen | PFLEGE |
| `frmImport` | Importassistent (Verträge, CATS) | ADMIN / PFLEGE |
| `frmKlaerung` | Nicht zugeordnete CATS-Stunden klären | PFLEGE |
| `frmForecastOverride` | Manuelle Forecast-Korrektur | PFLEGE |
| `frmMassnahme` | Maßnahme anlegen/bearbeiten | PFLEGE |
| `frmVerlaengerung` | Verlängerung/Nachtrag erfassen | PFLEGE |
| `frmAuswahl` | Generische Auswahl (Vertrag/MA/Projekt) mit Filter | alle |
| `frmKonfiguration` | Parameter, Schwellwerte, Feiertage, Saison | ADMIN |
| `frmImportMapping` | Spaltenmapping pflegen | ADMIN |
| `frmBenutzer` | Rollen pflegen | ADMIN |
| `frmFortschritt` | Fortschrittsanzeige bei langen Läufen (nicht modal) | – |
| `frmMeldung` | Ergebnis-/Fehlerdialog mit scrollbarer Liste und „In Zwischenablage kopieren“ | – |

## 10.3 Detaildefinitionen

### `frmSuche`
- **Eingabe:** Suchtext (ab 2 Zeichen, Suche bei Enter oder 300 ms nach Tippen).
- **Filter:** Checkboxen Objekttyp (Mitarbeiter, Vertrag, Projekt), Optionen „nur aktive“, Ampel (alle/gelb+/rot).
- **Suche in:** Name, Vorname, PERNR, Vertragsnr., SAP-Bestellnr., Bezeichnung, Projekt-ID/-Name, Lieferant.
- **Ergebnis:** ListBox: Typ | Schlüssel | Bezeichnung | Projekt | Ende | Ampel.
- **Aktionen:** Öffnen (Bearbeitungsformular), Dashboard anzeigen (setzt Dropdown auf `DB_*` und springt hin).
- *Begründung:* Ein zentraler Einstieg statt Suchfeld in jedem Formular – Anwender kennen meist nur
  einen Namen oder eine Bestellnummer.

### `frmMitarbeiter` (Assistent, MultiPage mit 3 Seiten)
1. **Person:** MA-Art (Optionsfeld Intern/Extern – steuert Sichtbarkeit), PERNR, Nachname*, Vorname*,
   OE, Kostenstelle, Lieferant (nur extern, ComboBox), Eintritt, Austritt, CATS-relevant.
   Dublettenprüfung beim Verlassen von Name/PERNR („Es existiert bereits *Müller, Jan (MA000231)* –
   trotzdem anlegen?“).
2. **Verträge:** Liste bestehender Zuordnungen; Buttons „Zuordnen…“ (→ `frmZuordnung`), „Neuer Vertrag…“
   (→ `frmVertrag` mit vorbelegtem MA).
3. **Zusammenfassung:** Prüfergebnis, Speichern.
- **Bearbeitungsmodus:** Gleiches Formular, Seiten als Reiter frei anwählbar, Historie-Button
  (Änderungsprotokoll zu diesem MA).
- **Statuswechsel** auf `AUSGESCHIEDEN` fragt nach Ende aller offenen Zuordnungen.

### `frmVertrag` (Vertragsassistent, MultiPage mit 6 Seiten)
1. **Herkunft:** „Aus SAP-Bestellung übernehmen“ (Auswahl aus importierten, noch nicht angereicherten
   SAP-Positionen) oder „Manuell anlegen“ (z. B. interne Beauftragung, Vorab-Erfassung vor Bestellung).
2. **Stammdaten:** Bezeichnung*, Vertragsnr., SAP-Bestellung/Position (gesperrt bei SAP-Herkunft),
   Vertragsart*, Projekt* (ComboBox), Projektleiter, Vertragsverantwortlicher*, Lieferant, Status.
3. **Laufzeit:** Start*, Ende*, Verlängerungsoption + „bis“, Kündigungsfrist (Tage oder Auswahl
   „1/3/6 Monate zum Monatsende“ → wird in Tage umgerechnet und angezeigt), Beschaffungsvorlauf.
   **Live-Anzeige:** Laufzeit in Arbeitstagen, berechneter Entscheidungstermin.
4. **Budget & Konditionen:** Abrechnungseinheit, Std/PT, Budget PT*, Budget EUR*, Max PT/EUR;
   Konditionsliste (Gültig ab/bis, Tagessatz) mit Hinzufügen/Entfernen.
   **Live-Plausibilisierung:** `Budget_PT × Tagessatz` vs. `Budget_EUR` mit Abweichung in %.
5. **Mitarbeiter:** Zuordnungen (MA, ab, bis, Auslastung %, Kontingent PT); Summe Kontingente vs. Budget.
6. **Prüfung:** Alle Validierungsfehler/-warnungen; Speichern nur ohne Fehler.
- **Bearbeiten:** Bei Änderung von Budget/Ende/Satz fragt das Formular nach **Grund** und schreibt
  `tbl_Vertragsaenderung` (`QUELLE = MANUELL`).
- *Begründung Assistent:* Verträge haben ~30 Felder; ein Assistent mit Live-Feedback reduziert Fehler
  massiv gegenüber einer langen Maske und erzwingt die Reihenfolge, in der Abhängigkeiten
  (Laufzeit → Konditionen → Zuordnungen) validiert werden können.

### `frmProjekt`
Projekt-ID*, Name*, Verantwortlicher, Budget EUR, Status; Liste Kontierungsmuster (Kontierung, Typ,
Priorität) mit Test-Button „Welche Kontierungen aus CATS passen auf dieses Muster?“ (zeigt Treffer
aus `tbl_CATS`). Kennzahl: Summe Vertragsbudgets vs. Projektbudget.

### `frmZuordnung`
Vertrag (ComboBox mit Filter), MA (ComboBox), Gültig ab/bis (Default = Vertragslaufzeit),
Auslastung %, Kontingent PT. Prüfungen: Zeitraum innerhalb Vertragslaufzeit; Warnung, wenn Summe
Auslastung des MA in einem Zeitraum > 100 % (Überbuchung); Warnung bei Überlappung gleicher MA/Vertrag.

### `frmImport` (Importassistent, MultiPage mit 5 Schritten)
1. **Typ & Datei:** Importtyp (Verträge/CATS), Datei wählen (Dialog), Anzeige Dateigröße/-datum;
   bei CATS: Zeitraum (wird aus Datei vorgeschlagen: min/max Datum; Nutzer bestätigt oder passt an).
   Warnung, wenn identischer Datei-Hash bereits importiert wurde.
2. **Spaltenerkennung:** Tabelle Zielfeld | erkannte Quellspalte | Beispielwert; nicht erkannte
   Pflichtfelder rot; Zuordnung per ComboBox korrigierbar, optional „als Mapping speichern“ (ADMIN).
3. **Validierung:** Zähler (gelesen, gültig, Warnungen, Fehler); Fehlerliste mit Zeile/Feld/Wert/Meldung;
   Export der Fehlerliste. Fehlerhafte Zeilen werden übersprungen, nicht der ganze Import –
   **außer** Fehlerquote > konfigurierbare Schwelle (Default 5 %) → Abbruch empfohlen.
4. **Vorschau/Auswirkung:**
   - Verträge: neu / geändert (mit Feld-Diff) / unverändert / in SAP nicht mehr enthalten.
   - CATS: Zeilen, die im Zeitraum ersetzt werden (alt vs. neu Stunden), Zuordnungsquote
     (z. B. „96,4 % der Stunden zugeordnet, 112 h offen“), unbekannte PERNR.
5. **Ausführen & Ergebnis:** Fortschritt, Ergebnis, Import-ID, Option „Anschließend neu berechnen“
   (Default an), Link zu `L_Klaerung`.
- *Begründung Vorschau vor Commit:* Der häufigste reale Fehler ist der falsche Export (falscher Zeitraum,
  falsche Variante). Die Vorschau zeigt das **bevor** Daten ersetzt werden.

### `frmKlaerung`
Liste offener Stunden verdichtet (PERNR/MA, Kontierung, Monat, Stunden, Vorschlag).
Vorschlagslogik: Verträge mit Zuordnung dieses MA oder Verträge im Projekt der Kontierung.
Aktionen: „Vertrag zuweisen“ (erzeugt Regel in `tbl_CATS_Override` mit Zeitraum), „Ignorieren“
(mit Begründung, z. B. interne Gemeinkosten), „MA anlegen“ (unbekannte PERNR → `frmMitarbeiter`
vorbelegt), „Kontierungsmuster anlegen“ (→ `frmProjekt`).
**Regeln ändern:** Ein Klick auf eine vorhandene Regel der Person lädt sie in die Felder; „Regel speichern“ ändert
sie dann (gleiche ID, Änderungsprotokoll), „Neue Regel“ leert die Felder. Alle Regeln stehen in der Liste
`L_Regeln` (Startseite → Pflegen → Zuordnungsregeln); Doppelklick öffnet die Maske für diese Regel ohne offene
Buchungen (`modKlaerung.RegelGruppe`).

### `frmForecastOverride`
Vertrag (fix), aktuelle Werte (Rate, FC PT/EUR, Methode), Art (`RATE` PT/Arbeitstag, `END_PT`,
`ENDE_EINSATZ` Datum), Wert, gültig bis* (Default + 3 Monate), Begründung* (min. 10 Zeichen).
Live-Vorschau: Forecast neu.

### `frmMassnahme`
Vertrag, Titel*, Beschreibung, Verantwortlich*, Fällig*, Status, Ergebnis. Aus `L_Risiken` per
Doppelklick → „Maßnahme anlegen“.

### `frmJahresziel`
Jahre des Vertrags mit Ziel PT, Ist PT, Forecast zum 31.12. und Abweichung (aus der letzten Berechnung);
Pflege von Jahr*, Ziel PT*, Bemerkung; „Vorschlag nach Arbeitstagen“ (Budget PT anteilig); Summe der Ziele im
Vergleich zum Budget. Aufruf: Startseite „Jahresziele pflegen“, Vertrags-Dashboard „Jahresziele“, Doppelklick in
`L_Jahresziele`. Nach Änderungen Rückfrage „Jetzt neu berechnen?“.

### `frmVerlaengerung`
*Umsetzung Phase 9a:* Konzentriert auf den Folgevertrag – neu anlegen (Entwurf ab Ende + 1 mit Stammdaten,
neuem Ende/Budget/Tagessatz und den laufenden Zuordnungen) oder einen vorhandenen, z. B. importierten Vertrag als
Nachfolger verknüpfen (`VORGAENGER_ID`, Zyklusprüfung); Eintrag in `tbl_Vertragsaenderung` (Art FOLGEVERTRAG).
Laufzeit-, Budget- und Satzänderungen am selben Vertrag pflegt der Vertragsassistent (mit Änderungsgrund) bzw. bei
SAP-Verträgen der Import (Feldhoheit SAP).
Ursprüngliches Konzept: Art (Laufzeitverlängerung, Budgetaufstockung, neuer Satz, Folgevertrag).
„Folgevertrag“ legt neuen Vertrag mit `VORGAENGER_ID` an und kopiert Zuordnungen.
*Begründung:* In SAP ist eine Verlängerung oft eine **neue Bestellung** – die Verkettung erhält die
Historie (Einsatzdauer, Kostentrend über Vertragsgenerationen).

### `frmKonfiguration` (ADMIN, Reiter)
Allgemein (Std/PT, Vorlauf, Bundesland, Datenschutzschalter), Forecast (Gewichte – Summe muss 1 sein,
Mindestmonate, Saison an/aus, Dämpfung), Schwellwerte (Raster aus `tbl_Schwellwert`),
Feiertage (Liste + „Feiertage für Jahr X generieren“ – bewegliche Feiertage über Osterformel),
Saisonfaktoren (manuell/berechnet, Button „aus Historie berechnen“).

*Umsetzung Phase 7b:* Reiter **Parameter** (alle Zeilen von `tbl_Config` mit Typprüfung und Wertebereichen,
z. B. Gewichte 0..1, Mindestmonate ganzzahlig, Bundesland-Kürzel, `DATENSTAND_MANUELL` leer oder Datum;
`SCHEMA_VERSION` nicht änderbar) und **Ampel-Schwellwerte** (Aktiv, Gelb ab, Rot ab; Reihenfolge passend zur
Vergleichsrichtung). Änderungen werden vorgemerkt („Übernehmen“) und gemeinsam gespeichert, damit z. B. die
Forecastgewichte zusammen geändert werden können (Summe 1). Speichern nur mit Rolle ADMIN, Protokoll in
`tbl_Aenderung`; danach wird eine Neuberechnung angeboten. Eine Änderung des Bundeslands ergänzt dessen fehlende
Feiertage; geänderte Faktoren für 24./31.12. werden in alle vorhandenen Zeilen dieser Tage in `S_Feiertag` übernommen. Fachlogik: `modKonfiguration`.
Die Reiter Feiertage und Saisonfaktoren folgen später (bis dahin `S_Feiertag`/`S_Saison` bzw.
`Admin_FeiertageErzeugen`).

### `frmAuswahl`
Generisch: Typ wird übergeben; Filtertextbox + ListBox; Rückgabe Schlüssel. Wird von allen Formularen
für Auswahlen mit > 50 Einträgen verwendet, weil ComboBoxen bei Hunderten Einträgen unbedienbar werden.

### `frmFortschritt` / `frmMeldung`
Fortschritt: Schritttext + Balken (Label-Breite), `DoEvents` nur alle n Zeilen.
Meldung: Titel, Text, scrollbare Liste, Kopieren – ersetzt `MsgBox` bei langen Fehlerlisten.
