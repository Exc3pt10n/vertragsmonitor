# Vertragsmonitor – Administratorhandbuch

Für die Rolle ADMIN. Stand: Version 0.15.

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
| `AUFBEWAHRUNG_MONATE_EINZEL` | *noch nicht wirksam* – Verdichtung alter CATS-Einzelbuchungen ist offen (Phase 9b) |

## 4. Update auf eine neue Version

1. Neuen Stand aus dem Repository holen.
2. `Build_Run` in der **vorhandenen** Arbeitsmappe: Code, Masken, neue Tabellen/Spalten und Texte werden
   ergänzt; Daten bleiben erhalten. Ändert sich `BOOT_VERSION`, vorher `build/modBootstrap.bas` neu importieren.
3. Kompilieren, `Test_RunAll`, `Test_Handtest` (läuft auf einer Kopie).
