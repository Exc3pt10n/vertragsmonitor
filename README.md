# Vertragsmonitor

Excel-VBA-Anwendung zur Vertrags-, Budget- und Forecastüberwachung für interne und externe
Mitarbeiter auf Basis von SAP-Exporten (Bestellungen, CATS). SAP bleibt führend, Excel ist das
Analyse-, Forecast- und Steuerungswerkzeug.

**Status:** Konzeptphase – noch kein Code.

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

## Die wichtigsten Entscheidungen auf einen Blick

1. **CATS → Vertrag über eine Regelkaskade** (Bestellbezug → MA+Projekt+Datum → MA+Datum → Klärung).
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

## Offene Klärungspunkte (vor Umsetzung)

| # | Frage | Warum relevant |
|---|---|---|
| K1 | Buchen Externe in CATS? Mit Bestellbezug (EBELN/EBELP)? | Bestimmt Zuordnungsqualität und ob ein Leistungsnachweis-Import nötig ist |
| K2 | Wie viele Stunden sind ein PT? Einheitlich oder je Vertrag? Abrechnung nach Tagen oder Stunden? | Systematische Abweichungen von 2–6 % |
| K3 | Ist ein „Vertrag“ eine Bestellposition, eine Bestellung oder ein Kontrakt mit Abrufen? | Schlüssel des Vertragsimports |
| K4 | Welche SAP-Transaktionen dürfen genutzt werden (ME2N, ME3N, CATS_DA, CADO, SE16N)? | Importformat und verfügbare Felder |
| K5 | Mengengerüst: Anzahl MA, Verträge, CATS-Zeilen pro Monat? | Performance-Annahmen prüfen |
| K6 | Sind Betriebsrat und Datenschutz eingebunden? Dürfen interne MA personenbezogen ausgewertet werden? | Rechtliche Zulässigkeit (§ 87 BetrVG, DSGVO) |
| K7 | Makrorichtlinie: Signatur per Firmenzertifikat oder vertrauenswürdiger Speicherort möglich? | Ohne Klärung läuft das Tool nicht |
| K8 | Wer pflegt (Anzahl Personen), wer liest – und lesen Manager im Browser? | Rollen- und Dashboardkonzept |
| K9 | Bundesland für Feiertage, übliche Kündigungsfristen und Beschaffungsvorlauf? | Defaults für Kalender und Entscheidungstermin |

Für die Umsetzung mit Claude Code siehe [CLAUDE.md](CLAUDE.md) und Kapitel 20.
