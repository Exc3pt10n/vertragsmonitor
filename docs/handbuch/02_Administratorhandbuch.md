# Vertragsmonitor – Administratorhandbuch

Für die Rolle ADMIN. Stand: Version 0.18.

## 1. Einrichtung

1. **Build** nach `build/ANLEITUNG.md` (Repository-Ordner, `Build_Run`, VBA kompilieren, `Test_RunAll`).
2. **Benutzer und Rollen** (Startseite → Verwaltung): sich selbst zuerst als Administrator eintragen
   (Schaltfläche „Meine Kennung“), dann Pflegende und Leser. Solange die Liste leer ist, sind alle Administrator.
   Rollen steuern nur die Oberfläche – sie sind **keine Sicherheitsgrenze**; Schreibrechte regelt die Ablage
   (SharePoint-Berechtigungen, Phase 10).
3. **Konfiguration** (Startseite → Verwaltung):
   - Reiter *Parameter*: siehe Abschnitt 3.
   - Reiter *Ampel-Schwellwerte*: Gelb-/Rot-Schwellen je Indikator, optional je Vertragsart.
   - Reiter *Feiertage*: Feiertage des Bundeslands je Jahr erzeugen, betriebliche freie Tage ergänzen.
   - Reiter *Saisonfaktoren*: manuell oder „Aus Historie berechnen“ (ab 12 Monaten mit je 20 Beobachtungen);
     wirkt nur mit `FC_SAISON_AKTIV` = ja.
   Änderungen werden im Änderungsprotokoll (`S_Aenderung`) festgehalten und wirken ab der nächsten Neuberechnung.
4. **Projekte mit Kontierungsmustern** anlegen – davon hängt die automatische Freigabe ab.

## 2. Betrieb

| Thema | Vorgehen |
|---|---|
| Sicherung | Vor jedem Import automatisch (`SICHERUNG_VOR_IMPORT`, `SICHERUNG_ANZAHL`); zusätzlich die Datei regelmäßig sichern |
| Verwaiste Sperre | Hinweis beim Öffnen; wird beim nächsten Import/Neuberechnen übernommen oder per `Alt+F8` → `Admin_SperreAufheben` gelöst |
| Dashboards defekt/verschoben | `Alt+F8` → `Admin_DashboardsNeuAufbauen` (setzt Filter zurück) |
| Feiertage fehlen für neue Jahre | Konfiguration → Feiertage → „Fehlende Feiertage erzeugen“ |
| Entwicklermodus | `Admin_DevModusUmschalten`: zeigt alle Blätter, hebt den Blattschutz auf – nur zur Fehlersuche |
| Protokoll | `S_Log` (Fehler, Importe, Berechnungen), `S_Aenderung` (wer hat was geändert), `S_ImportFehler` |
| Datenschutz | `INTERN_PERSONENBEZUG` = nein: interne Mitarbeiter ohne Ampel und nicht im Mitarbeiter-Dashboard |
| Spaltenmapping der Importe | `schema/seeds/import_mapping.csv` im Repository; wird bei jedem Build übernommen (Blatt `S_ImportMapping` nicht von Hand ändern) |

## 3. Wichtige Parameter (`S_Config`)

| Parameter | Bedeutung |
|---|---|
| `STD_JE_PT_DEFAULT` | Stunden je Personentag (8) |
| `BESCHAFF_VORLAUF_TAGE` | Vorlauf für den Entscheidungstermin (42 Tage) |
| `BUNDESLAND`, `KAL_FAKTOR_24_12`, `KAL_FAKTOR_31_12` | Feiertagskalender |
| `FC_GEWICHT_3M/6M/GES` | Gewichte der Ist-Raten im Forecast (Summe 1) |
| `FC_MIN_MONATE_IST` | ab so vielen Ist-Monaten zählt die Ist-Rate voll |
| `FC_SAISON_AKTIV`, `FC_SAISON_DAEMPFUNG` | Saisonfaktoren |
| `TREND_SCHWELLE`, `BURN_MIN_ZEIT_PCT`, `UNTERAUSSCH_MIN_ZEIT_PCT` | Trend und Ampelvoraussetzungen |
| `VERL_HINWEIS_FC_QUOTE` | „Verlängerung vermutlich“ ab Forecast/Budget (0,9) |
| `CATS_STATUS_FILTER`, `ZUORD_R4_AKTIV`, `ZUORD_R5_AUTO` | CATS-Import und Zuordnungsregeln |
| `FLM_MENGE_JE_PERSON`, `FLM_AUTO_FREIGABE` | FLM-Import und automatische Freigabe |
| `INTERN_PERSONENBEZUG` | Datenschutzschalter |
| `IMPORT_FEHLERQUOTE_MAX`, `CSV_CHARSET`, `CSV_TRENNZEICHEN` | Importprüfung und CSV-Format |
| `SPERRE_MAX_STUNDEN`, `LOG_MAX_ZEILEN`, `SICHERUNG_*` | Betrieb |
| `DATENSTAND_MANUELL` | Datenstand von Hand (für Auswertungen zu einem Stichtag); leer = automatisch |
| `AUFBEWAHRUNG_MONATE_EINZEL`, `CATS_ARCHIV_BIS` | Aufbewahrung der CATS-Einzelbuchungen (24 Monate) und letzter verdichteter Monat (wird gesetzt, nicht ändern) |

## 4. Update auf eine neue Version

Es gibt zwei Wege. **Vorher immer** die Produktivdatei schließen und eine Kopie ablegen.

**Weg A – Build in der vorhandenen Datei** (wenn auf dem Rechner das Repository liegt und „Zugriff auf das
VBA-Projektobjektmodell vertrauen“ erlaubt ist):
1. Neuen Stand aus dem Repository holen.
2. `Build_Run` in der **vorhandenen** Arbeitsmappe: Code, Masken, neue Tabellen/Spalten und Texte werden
   ergänzt; Daten bleiben erhalten. Ändert sich `BOOT_VERSION`, vorher `build/modBootstrap.bas` neu importieren.
3. Kompilieren, `Test_RunAll`.

**Weg B – neue Datei bauen und Daten übernehmen** (Standard, wenn auf dem Arbeitsrechner nicht gebaut werden kann):
1. Auf einem Rechner mit Repository eine **neue, leere** Mappe bauen (`build/ANLEITUNG.md`), kompilieren,
   `Test_RunAll`. Die Datei enthält keine Echtdaten und darf transportiert werden.
2. Auf dem Arbeitsrechner die neue Datei neben die alte legen (anderer Dateiname, z. B. mit Versionsnummer),
   ggf. „Zulassen“ in den Dateieigenschaften setzen, öffnen.
3. Startseite → Verwaltung → **Daten aus alter Version** → alte Datei wählen. Übernommen werden alle
   Stammdaten, Verträge, Zuordnungen, CATS-Buchungen und Monatswerte, Klärungsregeln, Maßnahmen,
   Forecast-Anpassungen, Jahresziele, Feiertage, Saisonfaktoren, Benutzer, Importhistorie, Änderungsprotokoll,
   Log und **Snapshots** (Prognoseverlauf). Konfiguration und Ampel-Schwellen werden gemischt (eigene Werte bleiben,
   neue Parameter kommen dazu), Nummernkreise laufen weiter. Spaltenmapping und Texte kommen aus der neuen Version.
   Danach wird automatisch neu berechnet; der Bericht nennt je Tabelle die Zeilenzahl.
4. Stichprobe: Anzahl Verträge, ein Vertrags-Dashboard, Jahresziele, letzte Importe in der Importhistorie.
5. Neue Datei speichern und künftig verwenden; die alte Datei archivieren (nicht mehr bearbeiten).

## 5. Monatlicher Ablauf (Checkliste)

1. FLM-Export und CATS-Export des Vormonats aus SAP ziehen (Layouts nicht ändern, siehe Anwenderhandbuch).
2. Import FLM, dann Import CATS (Sicherung entsteht automatisch).
3. Offene Freigaben und Klärungsliste abarbeiten, ggf. „CATS neu zuordnen“.
4. Neu berechnen; Risiken, Auslauf und Jahresziele prüfen; Maßnahmen anlegen.
5. Management-Dashboard als PDF ablegen; Datei speichern.
6. Einmal im Jahr (Dezember): Feiertage des Folgejahres erzeugen, Jahresziele des Folgejahres pflegen,
   **CATS-Buchungen verdichten** (Verwaltung): Einzelbuchungen älter als `AUFBEWAHRUNG_MONATE_EINZEL` Monate entfallen,
   ihre Monatswerte bleiben eingefroren. Vorher offene Stunden dieser Monate klären – danach geht das nicht mehr.

**Personalnummer korrigieren:** Bei **internen** Mitarbeitern dürfen Administratoren die Personalnummer in der
Mitarbeitermaske ändern (z. B. Benutzerkennung statt CATS-Personalnummer erfasst). Danach fragt die Maske, ob
„CATS neu zuordnen“ laufen soll – erst dann landen die Buchungen der richtigen Nummer beim Mitarbeiter. Bei externen
Mitarbeitern bleibt die Nummer gesperrt (kommt aus dem FLM-Import).

## 6. Störungen

| Symptom | Ursache / Abhilfe |
|---|---|
| „Makros wurden blockiert“ | Datei-Eigenschaften → „Zulassen“, oder vertrauenswürdiger Speicherort; sonst IT |
| Import erkennt Spalten nicht | Exportlayout in SAP geändert → Spaltennamen in `schema/seeds/import_mapping.csv` ergänzen, neue Version bauen (Weg B) |
| Fehlermeldung mit Modul/Prozedur | steht in `S_Log`; Datei nicht speichern, wenn Daten unvollständig wirken, letzte Sicherung im Ordner `Sicherung` verwenden |
| Neuberechnung „gesperrt“ | anderer Benutzer arbeitet; bei verwaister Sperre `Admin_SperreAufheben` |
