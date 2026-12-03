# Vertragsmonitor

Excel-VBA-Anwendung zur Vertrags-, Budget- und Forecastüberwachung für interne und externe
Mitarbeiter auf Basis von SAP-Exporten (Bestellungen, CATS). SAP bleibt führend, Excel ist das
Analyse-, Forecast- und Steuerungswerkzeug.

**Status:** Phasen 0–7 und 8a abgenommen. Umgesetzt, Abnahme unter Windows steht aus: 8b/8c (Vertrags-, Projekt-,
Mitarbeiter-Dashboard, automatische Freigabe) und 9a (Maßnahmen, Folgevertrag, Konfiguration Feiertage/Saison,
Benutzerpflege, Sperre, Handbücher), 9b (Anpassung an die echten Exporte, Jahresziele je Vertrag und Kalenderjahr), 9c (Update-Weg mit Datenübernahme,
Go-live-Checkliste [docs/handbuch/04_Inbetriebnahme.md](docs/handbuch/04_Inbetriebnahme.md)).
Offen: Pilot mit echten Daten, SharePoint (Phase 10).
Build unter Windows: [build/ANLEITUNG.md](build/ANLEITUNG.md)

## Repository-Struktur

| Ordner | Inhalt |
|---|---|
| `docs/` | Konzept (Kap. 1–20), Entwurf Verfahrensbeschreibung für BR/DSB |
| `schema/` | Single Source of Truth: Blätter, Spalten, Vorbelegungen (CSV, UTF-8) |
| `src/` | VBA-Quelltext (`modules/`, `classes/`, `workbook/`); `modSchema.bas` ist generiert |
| `build/` | `modBootstrap.bas` (Build/Export) und Build-Anleitung |
| `tools/` | Python-Prüfungen (`check_all.py`), Generator für `modSchema`, Makro-Prüftest |
| `tests/results/` | Build- und Testprotokolle aus Windows |

## Konzept

| Teil | Kapitel | Datei |
|---|---|---|
| A | 1 Kritische Analyse · 2 Fehlende Anforderungen · 3 Verbesserungen | [docs/01_Analyse_und_Anforderungen.md](docs/01_Analyse_und_Anforderungen.md) |
| B | 4 Fachliches Datenmodell · 5 Technisches Datenmodell · 9 Alle Tabellen | [docs/02_Datenmodell_und_Tabellen.md](docs/02_Datenmodell_und_Tabellen.md) |
| C | 6 Blattkonzept · 7 VBA-Architektur · 8 Objektmodell | [docs/03_Excel_und_VBA_Architektur.md](docs/03_Excel_und_VBA_Architektur.md) |
| D | 10 UserForms | [docs/04_UserForms.md](docs/04_UserForms.md) |
| E | 11 Import SAP-Verträge · 12 Import SAP-CATS | [docs/05_Importprozesse.md](docs/05_Importprozesse.md) |
| F | 13 Forecastmodell · 14 Ampellogik · 15 Berechnungslogik | [docs/06_Forecast_Ampel_Berechnung.md](docs/06_Forecast_Ampel_Berechnung.md) |
| G | 16 Dashboards | [docs/07_Dashboards.md](docs/07_Dashboards.md) |
| H | 17 MVP · 18 Roadmap 2.0 · 19 Risiken · 20 Implementierungsplan | [docs/08_Release_Risiken_Implementierung.md](docs/08_Release_Risiken_Implementierung.md) |
| – | Verfahrensbeschreibung (Entwurf für BR/DSB) | [docs/09_Verfahrensbeschreibung_Entwurf.md](docs/09_Verfahrensbeschreibung_Entwurf.md) |
| – | Handbücher: Anwender · Administrator · Entwickler | [docs/handbuch/](docs/handbuch/01_Anwenderhandbuch.md) |

## Die wichtigsten Entscheidungen auf einen Blick

1. **CATS → Vertrag über eine Regelkaskade** (MA + PSP-Element + Datum → MA + Projekt + Datum → Klärung).
   Nicht zuordenbare Stunden werden sichtbar gemacht statt still verworfen.
2. **Feldhoheit:** Jedes Feld ist entweder SAP-, Excel- oder berechnet. SAP-Felder sind im Tool gesperrt.
3. **n:m Mitarbeiter ↔ Vertrag** mit Gültigkeitszeiträumen; Tagessätze mit Gültigkeit.
4. **Stichtag (Datenstand) statt HEUTE()**, Raten **je Arbeitstag**, Durchschnitte nur aus abgeschlossenen Monaten.
5. **Forecast:** gewichtete Run-Rate (L3M/L6M/Gesamt) mit Plan-Blending für junge Verträge,
   optional saisonbereinigt, Korridor (min/max), Reichweite, manuelle Overrides mit Ablaufdatum.
6. **Mehrdimensionale Ampel** (Laufzeit, Entscheidungstermin, Budget, Burn-Index, Forecast,
   Reichweite, Unterausschöpfung, Datenqualität) mit Begründungstext; Grau = nicht bewertbar.
7. **Entscheidungstermin** = Ende − Kündigungsfrist − Beschaffungsvorlauf als zentrales Steuerungsdatum.
8. **CATS-Import per Periodenersatz** (idempotent, Nachbuchungen werden übernommen).
9. **Berechnung in VBA, Darstellung in Formeln** → Dashboards auch in Excel im Browser lesbar.
10. **Snapshots ab Tag 1** – Prognoseverlauf ist nachträglich nicht rekonstruierbar.
11. **Single-Writer-Prinzip** auf SharePoint; AutoSave während VBA-Läufen aus.
12. **Reproduzierbarer Build aus Textquellen** (Git) + Python-Referenzrechnung für Tests.

## Klärungsstand

| # | Frage | Status | Auswirkung auf das Konzept |
|---|---|---|---|
| K1 | Buchen Externe in CATS? | ✅ Ja, auf PSP; der CATS-Export enthält zusätzlich Einkaufsbeleg/Position | Zuordnung zuerst über Bestellbezug (R1), sonst MA + PSP + Datum (R2), Kap. 12.4 |
| K2 | Stunden je PT? | ✅ 8 Stunden | Globaler Default 8,0; das optionale Feld je Vertrag bleibt für Ausnahmen bestehen |
| K3 | Vertrag = Bestellposition, Bestellung oder Kontrakt? | ✅ Bestellposition (03.12.2026), eine Person je Position | Verträge werden je **Bestellposition** gespeichert und optional zu **Vertragsgruppen** gebündelt. Eine Strukturanalyse im Vertragsimport zeigt, welche Bündelung passt. Klärt sich mit dem ersten ZDP90-Beispielexport |
| K4 | Verfügbare SAP-Quellen? | ◐ **FLM-Zuordnungen** (Person ↔ Bestellposition ↔ PSP, Menge in STD), **CATS-Export**, **SD-Abrechnungsbelege** (vermutlich ZDP90 = aufwandsbezogene Faktura) | Verträge, externe MA und Zuordnungen aus FLM (Kap. 11.5); CATS-Layout um Personalnummer ergänzen (Kap. 12.1); SD-Belege vorerst nicht im MVP (Kap. 11.6) |
| K5 | Mengengerüst? | ⏳ offen | Annahme: ≤ 500 MA, ≤ 1.500 Verträge, ≤ 150.000 CATS-Zeilen/Jahr |
| K6 | BR/DSB eingebunden? | ✅ Ja | Verfahrensbeschreibung (Zweck, Felder, Auswertungen, Zugriffe, Löschfristen) wird in Phase 0 erstellt; Konfiguration richtet sich nach der Vereinbarung |
| K7 | Makrorichtlinie? | ⏸ **Für den POC zurückgestellt:** Der POC wird lokal angelegt und ausgeführt; dort ist der Test bestanden. Test von SharePoint folgt vor dem Rollout (Phase 10) | Lokal bestätigt: Excel 365 64-bit/Windows, AutoSave per VBA steuerbar, Dictionary/ADODB.Stream/FSO/RegExp verfügbar, dynamische Arrays, deutsches Gebietsschema (Dezimal `,`, Liste `;`), Zugriff auf VBA-Projektobjektmodell erlaubt → automatischer Build möglich. Die SharePoint-Tauglichkeit (Sperre, AutoSave, formelbasierte Dashboards) bleibt im Design, damit die spätere Überführung kein Umbau wird |
| K8 | Wer pflegt, wer liest, Browser-Nutzung? | ⏳ offen | Annahme: 1–3 Pflegende, Leser auch im Browser |
| K11 | Ist ZDP90 die aufwandsbezogene Faktura (SD-Belege = Verkaufsseite)? Soll das Tool auch Abrechnung/Erlös überwachen oder nur das Einkaufsbudget beim Lieferanten? | ✅ nein (03.12.2026) – nur Einkaufsbudget, Quellen FLM und CATS | kein SD-/ZDP90-Import; bleibt Roadmap (Kap. 11.6) |
| K9 | Bundesland, übliche Fristen, Beschaffungsvorlauf? | ⏳ offen | Defaults: NW, 42 Tage Vorlauf |

**Alle Klärungsfragen (K1–K11, F1–F5) sind beantwortet.** Nächster Input: Protokolle und Rückmeldungen aus dem Pilot.

Für die Umsetzung mit Claude Code siehe [CLAUDE.md](CLAUDE.md) und Kapitel 20.
