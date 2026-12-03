# Vertragsmonitor – Anwenderhandbuch

Für Pflegende (Rolle PFLEGE) und Leser (Rolle LESER). Stand: Version 0.15.

## 1. Überblick

Der Vertragsmonitor überwacht Verträge mit externen Dienstleistern: Budgetverbrauch, Forecast bis Vertragsende,
Ampeln, auslaufende Verträge und fällige Verlängerungsentscheidungen. **SAP bleibt führend.** Verträge,
Mitarbeiter und Zuordnungen kommen aus der FLM-Auswertung, Arbeitszeiten aus CATS. Im Vertragsmonitor wird nur
ergänzt, was SAP nicht kennt: Projekt, Verantwortliche, Verlängerungsbedarf, Maßnahmen, Forecast-Anpassungen.

Alles startet auf der **Startseite** (`UI_Start`). Jede Liste und jedes Dashboard hat oben die Schaltfläche
**« Startseite**.

## 2. Der Monatsablauf

| Schritt | Wer | Wo |
|---|---|---|
| 1. FLM-Auswertung aus SAP (Transaktion `ZFLM_PERSON`) exportieren und **Import FLM** | Pflege | Startseite → Monatsablauf |
| 2. Ergebnis prüfen: neue Verträge werden **automatisch freigegeben**, wenn ihre Kontierung zu einem Projekt passt; offene Fälle unter **Offene Freigaben** | Pflege | Startseite → Monatsablauf |
| 3. CATS-Export (Vormonat) und **Import CATS** | Pflege | Startseite → Monatsablauf |
| 4. **Klärung** offener CATS-Stunden (falls angezeigt) | Pflege | Startseite → Monatsablauf |
| 5. Dashboards und Listen ansehen; Maßnahmen für rote Verträge anlegen | alle | Startseite → Auswertungen |

Nach jedem Import rechnet das Tool **automatisch** neu (Kennzahlen, Forecast, Ampeln, Listen, Dashboards).
Von Hand neu rechnen: **Kennzahlen berechnen**.

**Datenstand:** Alle Werte beziehen sich auf das Ende des letzten vollständig importierten CATS-Monats
(höchstens Ende des Vormonats). Der Datenstand steht oben in jeder Liste und jedem Dashboard.

## 3. Importe

1. **Import FLM** bzw. **Import CATS** → Datei wählen → der Assistent erkennt die Spalten.
2. **Analyse:** Der Assistent zeigt, was neu ist, was sich ändert, und listet Fehler und Hinweise.
   Bei hoher Fehlerquote rät er vom Import ab.
3. **Importieren:** Vorher wird automatisch eine Sicherungskopie im Ordner `Sicherung` neben der Datei abgelegt.
4. Dieselbe Datei wird nicht zweimal importiert (Prüfsumme). Bei CATS ersetzt ein neuer Import die Buchungen
   des gewählten Zeitraums.

**Offene Freigaben:** Importierte Verträge werden AKTIV, sobald Projekt (über die Kontierungsmuster des Projekts),
Verantwortlicher (vom Projekt), Laufzeit, Budget, Lieferant und Tagessatz vorliegen. Was fehlt, zeigt die Liste
„Offene Freigaben“ mit Grund. Meist genügt es, im **Projekt** das PSP-Element bzw. ein Muster (`P-4711*`) und einen
Verantwortlichen einzutragen – beim Speichern werden passende Entwürfe freigegeben.
Ein Vertrag, dessen Status Sie in der Maske von Hand ändern, wird danach nicht mehr automatisch angefasst.

## 4. Klärung offener CATS-Stunden

Stunden, die keinem Vertrag zugeordnet werden können (unbekannte Personalnummer, PSP-Element ohne Vertrag,
mehrdeutig), stehen in **Klärung**. Doppelklick auf eine Zeile öffnet die Klärung:
- Vertrag für einen Zeitraum festlegen (gilt als Regel auch für künftige Importe),
- Stunden ignorieren, oder
- einen unbekannten Mitarbeiter anlegen.

## 5. Stammdaten pflegen

| Maske | Inhalt | Hinweis |
|---|---|---|
| Projekt | Name, Verantwortlicher, Budget, **Kontierungen/PSP-Muster** | Muster mit `*`; kleinere Priorität gewinnt |
| Mitarbeiter | Stammdaten, Ein-/Austritt, CATS-relevant | Externe kommen aus FLM |
| Vertrag (Assistent) | Stammdaten, Laufzeit, Budget, Tagessätze, Zuordnungen | Felder aus SAP sind bei importierten Verträgen gesperrt (SAP ist führend) |
| Verlängerung / Folgevertrag | neuen Folgevertrag anlegen oder einen importierten Vertrag als Nachfolger verknüpfen | Die Kette zählt für die Einsatzdauer (AÜG) |
| Maßnahmen | Maßnahmen zu einem Vertrag mit Verantwortlichem und Fälligkeit | Liste „Maßnahmen“ zeigt offene zuerst |
| Zuordnungsregeln | manuelle Klärungen (Person, Kontierung, Zeitraum → Vertrag oder ignorieren) | Liste „Zuordnungsregeln“, Doppelklick zum Ändern oder Löschen – nicht im Tabellenblatt löschen |
| Jahresziele | PT, die je Kalenderjahr verbraucht werden sollen (Rest verfällt zum Jahresende) | „Vorschlag nach Arbeitstagen“ verteilt das Budget anteilig; danach neu berechnen |
| Forecast anpassen | Rate, erwartete End-PT oder Einsatzende mit Begründung und Ablaufdatum | läuft automatisch aus |

Leser sehen alle Masken nur zur Ansicht.

## 6. Auswertungen

**Listen** (Filtern/Sortieren über die Spaltenköpfe, Doppelklick öffnet Maske oder Dashboard):

| Liste | Zweck |
|---|---|
| Verträge | alle Verträge mit Kennzahlen und Ampel |
| Risiken | gelbe/rote/graue Verträge nach Risiko-Score |
| Auslauf und Verlängerung | Ende und Entscheidungstermin in 30/60/90 Tagen, „Verlängerung vermutlich“ |
| Maßnahmen | offene Maßnahmen nach Fälligkeit |
| Jahresziele Mitarbeiter | je Person (intern/extern): Ist bis zum letzten Buchungstag, Soll bis dahin, Vorsprung/Rückstand, Hochrechnung zum 31.12.; nach jedem CATS-Import aktuell | täglicher Blick „erreichen die Mitarbeiter ihre Jahresziele?“ |
| Jahresziele | Verträge mit Jahresziel: Forecast zum 31.12. gegen Ziel, nötige PT je Arbeitstag; Über- und Unterverbrauch zuerst |
| Offene Freigaben | importierte Entwürfe mit Grund |
| Importhistorie | alle Importe mit Zuordnungsquote |

**Dashboards** (funktionieren auch ohne Makros, z. B. in Excel im Browser):
- **Management:** Kacheln, Entscheidungen fällig, Toplisten, Diagramme; Filter Vertragsart/Verantwortlich/Lieferant.
- **Projekt**, **Vertrag**, **Mitarbeiter:** Auswahl oben in C3; Doppelklick auf eine Vertrags- oder Projekt-ID
  springt in das passende Dashboard.
- **Als PDF** speichert das Dashboard im Ordner `Export` neben der Datei.

**Ampel lesen:** ● Rot vor ▲ Gelb vor ○ Grün; ■ Grau = Datenqualität prüfen (z. B. kein Tagessatz, keine Buchung).
Die Begründung steht neben jeder Ampel; alle Indikatoren zeigt das Vertrags-Dashboard („Ampel je Indikator“).

## 7. Häufige Fragen

- **„Ein anderer Benutzer arbeitet gerade“:** Jemand importiert oder rechnet. Später erneut versuchen.
  Eine Sperre, die älter als 2 Stunden ist, gilt als verwaist und wird übernommen.
- **Zahlen wirken veraltet:** Datenstand oben prüfen; ggf. CATS-Import des Vormonats fehlt.
- **Vertrag fehlt in Ampeln/Dashboards:** Status ENTWURF wird nur auf Laufzeit/Entscheidung bewertet –
  „Offene Freigaben“ prüfen.
