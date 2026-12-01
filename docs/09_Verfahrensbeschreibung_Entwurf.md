# Verfahrensbeschreibung Vertragsmonitor – ENTWURF

*Diskussionsgrundlage für Betriebsrat und Datenschutzbeauftragte (K6). Keine Rechtsberatung.
Die rechtliche Bewertung (Rechtsgrundlage, Erforderlichkeit, Mitbestimmung) erfolgt durch die
zuständigen Stellen. Mit [ ] markierte Stellen sind noch festzulegen.*

## 1. Zweck

Der Vertragsmonitor überwacht Verträge für den Einsatz interner und externer Mitarbeiter. Er zeigt:
- den Verbrauch von Personentagen und Budget je Vertrag,
- die Prognose bis Vertragsende,
- Fristen für Verlängerungs- und Kündigungsentscheidungen.

Gegenstand der Bewertung ist der **Vertrag bzw. das Budget**, nicht die Person.

**Ausdrücklich nicht Zweck** ist die Leistungs- oder Verhaltenskontrolle einzelner Mitarbeiter.
Dazu gehören insbesondere:
- Vergleiche zwischen Personen,
- die Bewertung von Arbeitszeitmustern,
- die Auswertung von Anwesenheit.

## 2. Betroffene Personen

| Gruppe | Beschreibung |
|---|---|
| Interne Mitarbeiter | Beschäftigte, die auf Projekte mit überwachten Verträgen buchen |
| Externe Mitarbeiter | Beschäftigte von Lieferanten, die im Rahmen von Bestellungen eingesetzt werden |
| Anwender des Tools | Pflegende und Lesende (Protokoll- und Änderungsdaten) |

## 3. Datenkategorien und Herkunft

| Daten | Herkunft | Tabelle |
|---|---|---|
| Personalnummer, Name, Vorname, Mitarbeiterart, OE, Kostenstelle, Lieferant, Ein-/Austrittsdatum, Status | SAP „Fremdleistungsmanagement Zuordnungen“ (Externe), manuelle Pflege (Interne) | `tbl_Mitarbeiter` |
| Zuordnung Person ↔ Bestellposition mit Zeitraum; geplante Auslastung | SAP „Fremdleistungsmanagement Zuordnungen“, Auslastung manuell | `tbl_Zuordnung` |
| Zeitbuchungen: Personalnummer, Datum, Stunden, PSP-Element, Leistungsart, Status | SAP CATS (Export) | `tbl_CATS` |
| Monatssummen je Person und Vertrag | berechnet | `tbl_CATS_Monat` |
| Vertrags- und Bestelldaten (ohne Personenbezug) | SAP ZDP90 (Export) + Pflege | `tbl_Vertrag` u. a. |
| Benutzerkennung bei Änderungen, Importen, Protokolleinträgen | System | `tbl_Aenderung`, `tbl_Import`, `tbl_Log` |

**Nicht verarbeitet werden:**
- aus CATS: Erfassungsuhrzeit, Erstellt am, Letzte Änderung, Wochentag, Kurztext,
- aus der Auswertung „Fremdleistungsmanagement Zuordnungen“: Adresse/Liegenschaft, Telefon, E-Mail, Titel, Paten, BS-Kennung, Angelegt-/Geändert-Informationen,
- Abwesenheitsgründe (Krankheit, Urlaub o. Ä.),
- Uhrzeiten (Beginn und Ende),
- Pausen,
- Bewertungen von Personen.

## 4. Auswertungen

| Auswertung | Personenbezug |
|---|---|
| Verbrauch, Restbudget, Forecast, Ampel je Vertrag | mittelbar (über zugeordnete Personen) |
| Projekt- und Management-Übersichten | aggregiert |
| Mitarbeitersicht: Verträge einer Person, Summe geplanter Auslastung, Monatsstunden auf diesen Verträgen | direkt |

Für **interne** Mitarbeiter lässt sich die personenbezogene Mitarbeitersicht über den Schalter
`INTERN_PERSONENBEZUG` abschalten. Interne erscheinen dann nur in aggregierten Auswertungen.
Die Voreinstellung wird gemäß Vereinbarung festgelegt: [ ].

## 5. Zugriff

| Rolle | Rechte | Personenkreis |
|---|---|---|
| Admin | Konfiguration, Importe, Pflege | [ ] |
| Pflege | Stammdaten- und Vertragspflege, Importe | [ ] |
| Leser | Dashboards und Listen | [ ] |

- **POC:** Die Datei liegt lokal auf dem Rechner des Entwicklers und wird nur mit Testdaten bzw. mit
  [ ] Echtdaten betrieben.
- **Später:** Die Datei liegt in einer SharePoint-Bibliothek. Zugriff erhalten nur die berechtigten
  Personen, gesteuert über die SharePoint-Berechtigungen.
- **Grenze:** Ein Ausblenden von Blättern oder ein Blattschutz in Excel ist **keine** Zugriffskontrolle.
  Wer die Datei öffnen darf, kann technisch alle enthaltenen Daten sehen.

## 6. Speicherung und Löschung

| Daten | Frist (Vorschlag) |
|---|---|
| CATS-Einzelbuchungen | 24 Monate, danach Verdichtung auf Monatssummen (`AUFBEWAHRUNG_MONATE_EINZEL`) – **im POC noch nicht automatisiert**; vor dem Produktivbetrieb umzusetzen oder organisatorisch (Löschung durch den Admin) zu regeln |
| Monatssummen, Kennzahlen, Snapshots | bis [ ] Monate nach Vertragsende |
| Mitarbeiterstammdaten | Löschung bzw. Anonymisierung [ ] Monate nach Ende der letzten Zuordnung |
| Anwendungsprotokoll | rollierend, max. 5.000 Einträge |
| Änderungsprotokoll | [ ] |

## 7. Technische und organisatorische Maßnahmen

- Keine Übermittlung an Dritte, keine Cloud-Dienste außerhalb der Unternehmens-IT
  (POC lokal, später SharePoint).
- Einspielen der Daten nur über Importfunktionen mit Protokoll: wer, wann, welche Datei.
- Änderungsprotokoll für manuell gepflegte Felder.
- Datensparsamkeit: Es werden nur die für die Vertragsüberwachung nötigen CATS-Felder übernommen.
- Dokumentierter Quelltext (Git-Repository), dadurch nachvollziehbare Berechnungslogik.

## 8. Offene Punkte für die Abstimmung

1. Gilt eine bestehende Betriebsvereinbarung zu CATS, und deckt deren Zweckbindung diese Auswertung ab?
2. Voreinstellung `INTERN_PERSONENBEZUG`
3. Löschfristen (Abschnitt 6)
4. Rollen und Personenkreis (Abschnitt 5)
5. Sind Echtdaten im POC zulässig, oder werden nur anonymisierte Daten verwendet?
