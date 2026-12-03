# Build-Anleitung (Windows, Excel 365)

Der Build erzeugt die Arbeitsmappe `Vertragsmonitor.xlsm` vollständig aus diesem Repository:
VBA-Code, Blätter, Tabellen und Vorbelegungen. Er kann beliebig oft wiederholt werden.
Daten in den Tabellen bleiben dabei erhalten.

## Einmalige Vorbereitung

1. **Repository auf den PC holen**
   - GitHub → Branch `claude/gifted-davinci-wbsh4n` → **Code → Download ZIP** → entpacken,
     z. B. nach `C:\Projekte\vertragsmonitor`
   - oder `git clone`, falls Git vorhanden ist.
   Wichtig ist der oberste Ordner, in dem `schema`, `src` und `build` liegen.
2. **Zugriff auf das VBA-Projektobjektmodell** ist bei dir bereits erlaubt (Makro-Prüftest).
   Sonst: Datei → Optionen → Trust Center → Einstellungen für das Trust Center →
   Makroeinstellungen → „Zugriff auf das VBA-Projektobjektmodell vertrauen“.
3. **Leere Arbeitsmappe anlegen:** Excel → Neue leere Arbeitsmappe → speichern als
   **Excel-Arbeitsmappe mit Makros (*.xlsm)**, z. B. `C:\Projekte\Vertragsmonitor.xlsm`.
   Bitte **nicht** in den Repository-Ordner legen, damit keine Arbeitsdaten im Repo landen.
4. `Alt+F11` → **Datei → Datei importieren…** → `build\modBootstrap.bas` wählen → VBA-Editor schließen.

## Build ausführen

1. `Alt+F8` → `Build_Run` → **Ausführen**.
2. Den Repository-Ordner wählen. Beim nächsten Build ist er vorbelegt.
3. Die Sicherheitsabfrage bestätigen.
4. Am Ende erscheint eine Meldung mit der Zahl der Fehler und Warnungen. Die Datei wird gespeichert.

Das Protokoll liegt unter `tests\results\build_JJJJMMTT_HHMMSS.txt` im Repository-Ordner.

## Was du prüfen kannst

- Startseite `UI_Start` mit Programmversion `0.1.0`, Schemaversion `1` und Build-Zeitpunkt.
- Es gibt 33 Tabellenblätter (`D_…`, `R_…`, `S_…`), jedes mit einer leeren, formatierten Tabelle.
  `S_Config`, `S_Schwellwert`, `S_ImportMapping`, `S_Nummernkreis`, `S_Saison` und `S_Text`
  sind vorbelegt.
- Im Entwicklermodus (`DEV_MODUS = WAHR` in `S_Config`, Standard für den POC) sind alle Blätter
  sichtbar und ungeschützt. Mit `Alt+F8` → `Admin_DevModusUmschalten` werden Daten- und Systemblätter
  ausgeblendet und geschützt, so wie es später für Anwender vorgesehen ist.
- **Zweiter Build (Idempotenz):** `Build_Run` erneut ausführen. Im Protokoll muss bei jeder Tabelle
  „Tabelle vorhanden“ und bei den Vorbelegungen „0 neu“ stehen.
- Datei schließen und wieder öffnen: Es darf keine Meldung erscheinen (Prüfung der Schemaversion),
  Excel springt auf die Startseite.

## Nach jedem Build: alles kompilieren

Im VBA-Editor (`Alt+F11`) **Debuggen → Kompilieren von VBAProject**. VBA übersetzt den Code einer Maske sonst
erst, wenn sie geöffnet wird; Fehler darin zeigen weder Build noch `Test_RunAll` (Erfahrung 01.12.2026).
Erscheint eine Meldung, bitte Text und markierte Zeile schicken. Ist der Menüpunkt grau, ist alles übersetzt.

## Tests ausführen (ab Phase 2)

1. Nach dem Build `Alt+F8` → `Test_RunAll` → **Ausführen**.
2. Der Testlauf dauert einige Sekunden. Er legt kurz ein Blatt `X_Test` an und entfernt es wieder.
   Echte Daten werden dabei nicht verändert.
3. Am Ende erscheint eine Meldung mit der Zahl der bestandenen und fehlgeschlagenen Prüfungen.
   Das Protokoll liegt unter `tests\results\test_JJJJMMTT_HHMMSS.txt`.

Die Tests prüfen Zahlen- und Datumserkennung, den Feiertagskalender gegen eine unabhängige
Python-Berechnung, das Lesen von CSV- und Excel-Dateien sowie den Tabellenzugriff.

## Projektmaske von Hand testen (ab Phase 3a)

Auf der Startseite gibt es jetzt die Schaltflächen **Projekt anlegen** und **Projekt bearbeiten**.

1. **Projekt anlegen** → Projekt-ID `TEST-1`, Name `Testprojekt`, Budget `12.500,50`.
   Unter Kontierungen `P-4711*` (Typ PSP, Prio 10) hinzufügen → **Speichern**.
   Erwartung: Meldung „gespeichert“. In `D_Projekt` steht eine Zeile, in `D_Kontierung` eine Zeile,
   in `S_Aenderung` stehen zwei Einträge „angelegt“.
2. **Projekt bearbeiten** → Filter „test“ eingeben → `TEST-1` doppelklicken.
   Erwartung: Daten sind geladen, die Projekt-ID ist gesperrt, unten stehen Angelegt-Datum und Benutzer.
   Budget auf `13.000` ändern, eine zweite Kontierung `P-4712*` hinzufügen, **Speichern**.
   Erwartung: In `S_Aenderung` steht die Budgetänderung mit altem und neuem Wert.
3. **Fehlerfälle:** Ein zweites Projekt `TEST-2` mit der Kontierung `P-4711*` anlegen → Meldung „bereits
   dem Projekt TEST-1 zugeordnet“. Projekt ohne Namen speichern → Meldung „Pflichtfeld“.
   Budget `abc` → Meldung „muss eine Zahl sein“.
4. **Abbrechen** nach einer Änderung → Rückfrage „Ungespeicherte Änderungen verwerfen?“.

Bitte notieren, was sich anders verhält oder unpraktisch ist (Layout, Tastatur, Texte). Die Testprojekte
können danach in `D_Projekt`/`D_Kontierung` von Hand gelöscht werden (Entwicklermodus).

## Mitarbeiter, Suche und Listen von Hand testen (ab Phase 3b)

1. **Mitarbeiter anlegen** → Extern, Personalnummer `12345`, „Bucht in CATS“ angehakt,
   Name `Muster`, Vorname `Max`, Lieferant `L-100` (frei eingeben), Eintritt `heute`
   (wird beim Verlassen des Felds zum Datum), **Speichern**. Erwartung: Meldung mit der neuen ID `MA000001`.
2. **Doppelanlage:** einen zweiten `Muster, Max` mit anderer Personalnummer anlegen → Rückfrage
   „gibt es bereits“. Mit Personalnummer `00012345` → Meldung „bereits … zugeordnet“
   (führende Nullen werden beim Vergleich ignoriert).
3. **Regeln:** „Intern“ wählen → Lieferant wird gesperrt. Status `AUSGESCHIEDEN` ohne Austritt → Meldung.
   „Bucht in CATS“ ohne Personalnummer → Meldung.
4. **Bearbeiten:** Die Personalnummer ist gesperrt, mit Hinweis darunter.
5. **Suchen:** `muster`, `12345` oder einen Teil des Projektnamens bzw. der Kontierung eingeben, **Suchen**
   oder Enter. Doppelklick auf einen Treffer öffnet die Maske.
6. **Listen:** **Liste Mitarbeiter** bzw. **Liste Projekte** öffnen, über die Spaltenköpfe filtern und
   sortieren, auf eine Zeile doppelklicken → die Maske öffnet sich. Nach dem Speichern ist die Liste aktuell.
7. **Rollen (optional):** In `S_Benutzer` eine Zeile mit deinem Windows-Anmeldenamen und Rolle `LESER`
   eintragen, `Build_Run` ausführen. Erwartung: Auf der Startseite steht „Rolle Lesen“; „anlegen“ meldet
   fehlende Berechtigung; Masken öffnen nur zur Ansicht. Danach die Zeile wieder löschen und neu bauen
   (leere Tabelle = alle dürfen alles).

## Vertragsassistent von Hand testen (ab Phase 3c)

Voraussetzung: Projekt `TEST-1` und Mitarbeiter `Muster, Max` existieren (aus den vorigen Tests).

1. **Vertrag anlegen**:
   - **Seite 1:** Bezeichnung `Entwicklung Test`, Projekt `TEST-1`, Verantwortlich `Frau Test`,
     Art `EXTERN_DL`, Status `AKTIV`, Lieferant `L-100`.
   - **Seite 2:** Beginn `01.01.2026`, Ende `31.12.2026`, Kündigungsfrist `90`.
     Erwartung im Kasten „Berechnet“: 252 Arbeitstage und ein Entscheidungstermin im August 2026.
   - **Seite 3:** Budget PT `200`, Budget EUR `190.000`. Tagessatz `950` ohne Ab/Bis eingeben →
     **Hinzufügen**. Die Zeile übernimmt die Vertragslaufzeit. Der Hinweis unter dem Budget zeigt +0,0 %.
   - **Seite 4:** `Muster, Max` mit Auslastung `80` → **Hinzufügen**.
   - **Seite 5:** „Jetzt prüfen“. Erwartet: ein Hinweis „Entscheidungstermin überschritten“ (kein Fehler).
     **Speichern** → Meldung mit der neuen ID `V000001`.
2. **Bearbeiten**: Budget PT auf `220` ändern und **Speichern** → Meldung „Bitte einen Änderungsgrund angeben“,
   der Assistent springt auf Seite 5. Grund eintragen und speichern. In `D_VertragAend` steht die Änderung mit
   altem und neuem Wert und dem Grund.
3. **Fehlerfälle**:
   - Einen zweiten Tagessatz `01.07.2026` bis `31.12.2026` hinzufügen → „Jetzt prüfen“ meldet eine Überschneidung.
   - Den ersten Tagessatz auf `01.01.–30.06.` begrenzen und einen zweiten ab `02.07.` eingeben → „Lücke“.
4. **Überbuchung**: einen zweiten Vertrag mit `Muster, Max` zu 50 % im selben Zeitraum → Hinweis „zu 130 % ausgelastet“.
5. **Liste Verträge** und **Suchen** (Häkchen „Verträge“): Der Vertrag erscheint mit Mitarbeiter. Doppelklick öffnet ihn.

## Import FLM-Zuordnungen von Hand testen (ab Phase 4)

**Vorher:** `modBootstrap` neu importieren (Version 5), sonst werden die neuen Texte und das geänderte
Spalten-Mapping nicht übernommen. Danach `Build_Run` und `Test_RunAll`.

1. Startseite → **Import FLM-Zuordnungen**.
2. **Schritt 1:** **Datei…** → `tests\data\flm_sample.xlsx`. Unter dem Dateinamen stehen Größe und Datum.
3. **Weiter → Schritt 2:** Erwartet „Kopfzeile in Zeile 3“; alle Pflichtfelder haben eine Spalte, daneben ein
   Beispielwert. Die Spalten „Telefon Dienstleister“ und „E-Mail DL“ werden ignoriert.
4. **Weiter → Schritt 3:** Zusammenfassung 3 Lieferanten, 6 Mitarbeiter, 6 Verträge, 5 Tagessätze,
   7 Zuordnungen neu; 1 Fehler (Zeile 8 ohne Personalnummer) und 8 Hinweise: Zeile 9 Datum 31.02.2026 unlesbar
   (Feld bleibt leer), Zeile 11 „Gültig bis“ unlesbar, Zeile 12 doppelt, zwei Personen auf der Position
   4500000001/10 (erwartet: eine), Währung CHF und Ende 31.12.9999 (unbefristet) bei 4500000005/10, Person mit Löschkennzeichen,
   in SAP gelöschte Personenzuordnung in Zeile 13.
5. **Importieren:** Es kommt die Rückfrage wegen der hohen Fehlerquote (1 von 10 Zeilen) → **Ja**.
   Schritt 4 zeigt die Import-ID und die Zusammenfassung.
6. Kontrolle: **Liste Verträge** zeigt 6 Verträge im Status Entwurf (4500000005/10 ohne Ende und ohne Budget), **Liste Mitarbeiter** die neuen externen
   Mitarbeiter (Test, Tina inaktiv). Einen Vertrag öffnen: Bestellnummer und Position sind gesperrt.
7. **Idempotenz:** Den Import mit derselben Datei wiederholen. Schritt 1 meldet „bereits importiert“;
   Schritt 3 zeigt nur die Fehler und Hinweise, beim Importieren kommt „Nichts zu importieren“.
8. Optional: Eine Kopie der Datei anlegen, in Zeile 4 die Bestellmenge von 800 auf 960 ändern und importieren →
   Schritt 3 zeigt den Vertrag 4500000001/10 und die Zuordnung als „ändern“ mit alt → neu; nach dem Import
   steht die Budgetänderung mit Grund „Import …“ in `D_VertragAend`.

## CATS-Import von Hand testen (ab Phase 5a)

Voraussetzung: Der FLM-Handtest aus Phase 4 wurde in dieser Arbeitsmappe ausgeführt (Mitarbeiter
90000001 usw. und die Verträge 4500000001/10 … existieren). `modBootstrap` muss **nicht** neu importiert werden.

1. Startseite → **Import CATS** → Datei `tests\data\cats_handtest.xlsx`.
2. **Schritt 2:** Kopfzeile in Zeile 2; die Spalten „Erfassungsuhrzeit“ und „Kurztext“ werden ignoriert.
3. **Schritt 3:** Zeitraum ist mit `01.01.2026` bis `31.03.2026` vorbelegt. Erwartet:
   - 9 Zeilen gelesen, 1 nicht übernommen (Statusfilter), 8 Buchungen, 0 ersetzt.
   - Stunden 62, davon zugeordnet 38 (61,3 %), 3 offene Buchungen.
   - 2 Hinweise: Personalnummer 77777777 unbekannt; die Datei deckt den Zeitraum nicht ab (letzte Buchung
     02.03.2026 – Hinweis auf Teilexport, seit der Produktionsreife).
   - Monatszeilen 01/2026, 02/2026, 03/2026 und drei Zeilen „Offen“ (unbekannte Personalnummer,
     Buchung vor Zuordnungsbeginn, Kontierung KST1).
4. **Importieren** → Schritt 4 zeigt die Import-ID. In `D_CATS` stehen 8 Buchungen mit `ZUORD_REGEL`
   R1/R2/OFFEN…, in `D_CATS_Monat` die Monatssummen mit PT, EUR und Arbeitstagen.
5. **Periodenersatz:** Dieselbe Datei erneut importieren → Rückfrage „ersetzt 8 vorhandene Buchungen“ → **Ja**.
   `D_CATS` hat danach weiterhin 8 Zeilen.
6. **Teilzeitraum:** Erneut importieren, in Schritt 3 den Zeitraum auf `01.02.2026` bis `28.02.2026` ändern und
   **Neu prüfen** → 2 Buchungen ersetzen 2 vorhandene, 6 liegen außerhalb. Nicht importieren (Schließen).
7. **Neu zuordnen:** In `S_Config` `ZUORD_R4_AKTIV` auf `WAHR` setzen, Startseite → **CATS neu zuordnen**.
   Erwartet: Zuordnungsquote 74,2 %, 2 offene Buchungen (die Buchung auf KST1 hat jetzt R4).
   Danach `ZUORD_R4_AKTIV` wieder auf `FALSCH` setzen.

## Klärung offener CATS-Stunden von Hand testen (ab Phase 5b)

Voraussetzung: FLM- und CATS-Handtest (Phase 4/5a) in dieser Arbeitsmappe, `ZUORD_R4_AKTIV` = `FALSCH`.
Die Arbeitsmappe muss lokal gespeichert sein (für die Sicherungskopie). `modBootstrap` muss **nicht** neu
importiert werden.

1. **Build:** Im Protokoll stehen „Spalte ergaenzt: tbl_CATS.MA_NAME“ und das neue Blatt `L_Klaerung`;
   Schemaversion 4.
2. **CATS-Import** mit `tests\data\cats_handtest.xlsx` wiederholen (Rückfrage „ersetzt 8“ → Ja). Schritt 4 nennt
   die Sicherungskopie; neben der Arbeitsmappe gibt es den Ordner `Sicherung` mit der Kopie.
3. Startseite → **Klärungsliste**: 3 Zeilen mit je 8 Stunden – 77777777 „Neu, Nina“ (Personalnummer unbekannt),
   90000001 Kontierung KST1 02/2026 (Vorschlag: der Vertrag 4500000001/10), 90000002 P-4711-01 01/2026.
4. **Vertrag zuweisen:** Doppelklick auf 90000001/KST1. Der Vorschlag ist gewählt, Zeitraum 01.02.–28.02.2026,
   „Nur für Kontierung KST1“ angehakt. Begründung `Test Klärung` → **Regel speichern und neu zuordnen**.
   Erwartet: „Regel CO… gespeichert“, Zuordnungsquote 74,2 %, 2 offene Buchungen; die Zeile ist aus der
   Liste verschwunden, die Regel steht in `D_CATS_Override`.
5. **Regel prüfen und löschen:** Doppelklick auf 77777777. Vertrag zuweisen (beliebiger Vertrag), Zeitraum
   `01.02.2026` bis `28.02.2026`, Begründung `Test Februar` → speichern (die Januar-Buchung bleibt offen).
   Erneut Doppelklick auf 77777777: Die Regel steht unten in der Liste. Den Zeitraum wieder auf `01.02.2026` bis
   `28.02.2026` ändern (vorbelegt ist der Januar!), Vertrag und Begründung eintragen, speichern → Meldung
   „gibt es im Zeitraum schon die Regel …“. Regel in der Liste markieren → **Regel löschen** → Ja.
6. **Mitarbeiter anlegen:** Doppelklick auf 77777777 → **Mitarbeiter anlegen …**: Personalnummer 77777777,
   Nachname „Neu“, Vorname „Nina“ sind vorbelegt → speichern. Erwartet: weiterhin 2 offene Buchungen; in der
   Klärungsliste hat 77777777 jetzt den Grund „keine passende Zuordnung“, in `D_CATS` ist `MA_NAME` leer.
7. **Ignorieren:** Doppelklick auf 90000002 → **Ignorieren**, Begründung `Test ignorieren` → speichern.
   Erwartet: Zuordnungsquote 85,2 %, 1 offene Buchung (ignorierte Stunden zählen nicht mit).

## Kennzahlen von Hand testen (ab Phase 6a)

Voraussetzung: die Daten aus den Handtests von Phase 4 und 5 (FLM- und CATS-Import, Klärung) in dieser
Arbeitsmappe; `DATENSTAND_MANUELL` in `S_Config` leer.

1. Startseite → **Kennzahlen berechnen** (läuft auch automatisch nach jedem Import). Erwartet: „Datenstand 31.03.2026“ (Ende des CATS-Importzeitraums),
   4 Verträge, 4 Mitarbeiter (die vier aus dem FLM-Import; „Neu, Nina“ hat nur offene Buchungen). Wurden in
   den Tests der Phase 3 in derselben Mappe weitere Verträge angelegt, sind es entsprechend mehr.
2. Blatt `R_Kennzahl`, Zeile des Vertrags 4500000001/10 (Entwicklung Backend):
   - `LAUFZEIT_AT` 252, `VERGANGEN_AT` 63, `ZEIT_PCT` 25 %
   - `IST_PT` 3,75 und `IST_EUR` 3.600 (Januar 1,75 PT, Februar 1 PT über die Klärungsregel, März 1 PT)
   - `VERBRAUCH_PT_PCT` 1,875 %, `SOLL_PT` 50, `BURN_INDEX` 0,075
   - `RATE_GES` = `RATE_3M` = `RATE_6M` ≈ 0,0595 PT je Arbeitstag (genau 3 abgeschlossene Monate; unter 6 Monaten
     gilt für die 6-Monats-Rate die Gesamtrate)
   - `TREND` FALLEND, `ENTSCHEIDUNG_BIS` 19.11.2026 (Ende − 42 Tage Vorlauf), `REST_KT` 275
3. Blatt `R_ForecastMonat`: je Vertrag die Monate ab Vertragsbeginn bis März 2026 mit `TYP` IST und kumulierten
   Werten (4500000002/10 ab Februar; 4500000001/20 beginnt erst im Juli und hat noch keine Zeilen).
4. `R_MaKennzahl` und `R_ProjektKennzahl` sind gefüllt (ohne gepflegte Auslastung bleibt `AUSLASTUNG_PCT` leer).
5. **Datenstand von Hand:** In `S_Config` `DATENSTAND_MANUELL` = `15.02.2026` → **Kennzahlen berechnen** →
   Datenstand 28.02.2026, `IST_PT` des Vertrags 2,75. Danach den Wert wieder leeren.

## Forecast von Hand testen (ab Phase 6b)

Voraussetzung: Testmappe aus den bisherigen Handtests, `DATENSTAND_MANUELL` leer. `modBootstrap` muss **nicht** neu
importiert werden; der Build ergänzt fünf Spalten in `tbl_Kennzahl` (Schema 5).

1. **Kennzahlen berechnen.** In `R_Kennzahl` beim Vertrag 4500000001/10:
   - `FC_METHODE` GEWICHTET, `RATE_FC` ≈ 0,0595, `ENDE_EFF` 31.12.2026 (Erikas Zuordnung läuft bis Jahresende)
   - `FC_PT_ENDE` 15,00 (3,75 Ist + 0,0595 × 189 Rest-Arbeitstage), `FC_EUR_ENDE` 14.400, Mehrkosten 0,
     `REICHWEITE_DATUM` leer (Budget reicht)
   - 4500000001/20 (beginnt erst im Juli): `FC_METHODE` PLAN, Forecast 40 PT / 44.800 EUR
2. `R_ForecastMonat`: zusätzlich Zeilen mit `TYP` FC von April bis Dezember, `KUM_PT` endet bei 15.
   `R_Snapshot`: je Vertrag eine Zeile zum Datenstand 31.03.2026.
3. **Forecast anpassen** (Startseite) → Vertrag 4500000001/10 wählen. Oben stehen die aktuellen Werte.
   Art „Feste Rate“, Wert `0,5`, Begründung `Test feste Rate` → **Vorschau**: Forecast 98,25 PT / 94.320 EUR,
   Methode OVERRIDE_RATE. **Speichern und neu berechnen** → Meldung mit der neuen ID.
4. Erneut **Forecast anpassen** → derselbe Vertrag: Die Anpassung steht unten als „aktiv“. Eine zweite feste Rate
   speichern → Meldung „gibt schon die aktive Anpassung“. Art „Einsatzende“, Wert `30.09.2026`, Begründung
   `Test Einsatzende` → speichern. In `R_Kennzahl`: `ENDE_EFF` 30.09.2026, `OVERRIDE_AKTIV` WAHR.
5. Beide Anpassungen wieder löschen (markieren → **Anpassung löschen**). Danach wieder Forecast 15,00 PT.
6. **Performance:** `Alt+F8` → `Test_Performance`. Das Protokoll nennt die Zeiten für Zuordnung, Verdichtung und
   Berechnung; erwartet unter 30 s gesamt.

## Ampeln von Hand testen (ab Phase 7a)

Voraussetzung: Testmappe aus den bisherigen Handtests, keine aktiven Forecast-Anpassungen, `DATENSTAND_MANUELL` leer.

1. **Kennzahlen berechnen.** Alle Verträge sind Entwürfe; bewertet werden nur Laufzeit und Entscheidung →
   in `R_Kennzahl` überall `AMPEL` GRUEN. `R_AmpelDetail` hat je Vertrag 13 Zeilen (die meisten NA).
2. Vorbereitung: Importierte Verträge sind Entwürfe ohne Projekt und Verantwortlichen – beides ist für AKTIV Pflicht.
   Startseite → **Projekt anlegen** (z. B. `PRJ-TEST`, Name `Testprojekt`, Status AKTIV). Dann im Vertragsassistenten
   für 4500000001/10 auf Seite 1 **Projekt** `PRJ-TEST` und **Vertragsverantwortlicher** (z. B. `Frau Test`) eintragen.
   Vertrag 4500000001/10 auf Status **AKTIV** setzen. Eine Statusänderung braucht einen
   **Änderungsgrund** (Seite 5, z. B. `Test Ampel`); die Warnung „Entscheidungstermin überschritten“ beim Speichern
   ist richtig (sie bezieht sich auf heute) und kann bestätigt werden. Dann **Kennzahlen berechnen**.
   Erwartet: `AMPEL` GELB, Grund „Forecast nur 7,5% des Budgets – Unterausschöpfung“ (25 % der Laufzeit vorbei,
   Forecast 15 von 200 PT). In `R_AmpelDetail` für diesen Vertrag `UNTERAUSSCHOEPFUNG` GELB, `REICHWEITE` und
   `EINSATZDAUER` NA (Budget reicht bzw. Indikator nur für Arbeitnehmerüberlassung), die übrigen GRUEN.
3. Im selben Vertrag **Verlängerungsbedarf JA** und **Kündigungsfrist 300 Tage** eintragen, speichern, neu
   berechnen. Der Entscheidungstermin 23.01.2026 liegt vor dem Datenstand → `AMPEL` ROT, Grund beginnt mit
   „Verlängerungsentscheidung seit 67 Tagen überfällig (fällig am 23.01.2026)“, `EXPOSURE_EUR` 1.200
   (Ø Monatskosten), `RISIKO_SCORE` 3.001.200.
4. `R_ProjektKennzahl` hat jetzt eine Zeile `PRJ-TEST` mit der Ampel des Vertrags (ohne Projektbudget ist der
   Indikator Projektbudget neutral).
   `R_MaKennzahl`: Max Muster und Erika Beispiel (am 31.03. dem Vertrag zugeordnet) haben `AMPEL` ROT,
   `ANZ_KRITISCH` 1.
5. Zum Aufräumen Verlängerungsbedarf, Kündigungsfrist und Status zurücksetzen (Statusänderung wieder mit Grund).
6. `Test_Performance` erneut ausführen: Das Protokoll enthält jetzt auch die Zeit für die Ampeln; Summe unter 30 s.

## Listen und Konfiguration von Hand testen (ab Phase 7b)

**Automatisch:** `Alt+F8` → `Test_Handtest`. Das Makro speichert eine Kopie der Mappe in denselben Ordner
(`Handtest_Kopie_….xlsm`), spielt dort die Schritte unten durch (Vertrag aktiv/rot setzen, neu berechnen,
`L_Vertraege`/`L_Risiken`/`L_Auslauf`/`L_ImportHistorie` prüfen, Forecastgewichte, Schwellwert Entscheidung,
Faktor 24.12., manueller Datenstand, Datenschutzschalter), schließt die Kopie ohne Speichern und löscht sie.
Deine Mappe bleibt unverändert. Protokoll: `tests\results\handtest_….txt`. Voraussetzung: Mappe lokal
gespeichert und mindestens ein Vertrag, der am Datenstand läuft. Die Masken selbst (Doppelklick, Eingaben
in `frmKonfiguration`) prüft das Makro nicht – dafür einmal kurz die Schritte 3, 5 und 6 von Hand ansehen.

Voraussetzung: Testmappe aus den bisherigen Handtests (Projekt `PRJ-TEST` vorhanden), `DATENSTAND_MANUELL` leer,
Benutzer mit Rolle Administrator.

1. Startseite: neuer Bereich **Auswertungen** (Risiken, Auslauf und Verlängerung, Importhistorie) und
   **Verwaltung** (Konfiguration). **Kennzahlen berechnen**.
2. `L_Vertraege`: Zeile 2 beginnt mit „Datenstand 31.03.2026.“; Spalte **Ampel** mit Symbol und Farbe
   (○ Grün), dahinter Ist PT, Verbrauch %, Zeit %, Burn-Index, **Rate PT/AT mit 4 Nachkommastellen**, Forecast,
   Reichweite, Restreichweite (über 60 Monate als „> 60“), Entscheidung bis, Begründung. Nach Spalte Ampel
   filtern und sortieren – die Farben wandern mit.
3. Ampel-Handtest 7a Schritte 2 und 3 wiederholen (Vertrag 4500000001/10 AKTIV mit Projekt und Verantwortlichem,
   Verlängerungsbedarf JA, Kündigungsfrist 300 Tage, neu berechnen). Erwartet:
   - `L_Risiken`: der Vertrag in Zeile 1, **● Rot**, Rang 1, Exposure 1.200, Risiko-Score 3.001.200, Begründung
     „Verlängerungsentscheidung seit 67 Tagen überfällig …“.
   - `L_Auslauf`: der Vertrag mit Entscheidung **überfällig**, Tage bis Entscheidung −67,
     Verlängerung vermutlich **ja** (Verlängerungsbedarf JA).
   - Doppelklick auf die Zeile öffnet in beiden Listen den Vertrag.
4. `L_ImportHistorie`: alle bisherigen Importe, neueste oben; bei CATS-Importen Stunden und Zuordnungsquote.
5. **Konfiguration** → Reiter **Parameter**: `FC_GEWICHT_3M` wählen, neuer Wert `0,4`, **Übernehmen** → die Liste
   zeigt „* 0,4“. **Speichern** → Fehlermeldung „Forecastgewichte … müssen zusammen 1 ergeben (aktuell 0,9000)“.
   Dann `FC_GEWICHT_6M` auf `0,4`, Übernehmen, Speichern → „2 Änderung(en) gespeichert. Jetzt neu berechnen?“ →
   **Nein**. In `S_Aenderung` stehen zwei Zeilen (tbl_Config, alt/neu). Danach beide Werte zurück auf 0,5 und 0,3.
   Ungültige Eingaben ablehnen lassen: `FC_MIN_MONATE_IST` = `2,5`, `BUNDESLAND` = `XX`; `SCHEMA_VERSION` ist gesperrt.
6. Reiter **Ampel-Schwellwerte**: `ENTSCHEIDUNG` wählen, **Rot ab** `-100`, Übernehmen, Speichern, Neuberechnung
   **Ja** → der Vertrag ist jetzt **▲ Gelb** (67 Tage überfällig liegt unter der Rot-Schwelle von 100 Tagen) – die
   Schwellwertänderung wirkt nach der Neuberechnung. Gegenprobe: Gelb ab `30`, Rot ab `50` wird abgelehnt
   (bei „<=“ muss Gelb größer oder gleich Rot sein). Danach **Rot ab** wieder `0`, speichern, neu berechnen.
7. Aufräumen wie im Ampel-Handtest Schritt 5.
8. `Test_RunAll` (neu: Suite `modTest_Listen`) und `Test_Performance` ausführen. Durch den Wegfall der
   Dictionaries je Datensatz sollten Kennzahlen, Ampeln und Neuberechnung schneller sein als bisher (22,5 s).

## Management-Dashboard testen (ab Phase 8a)

1. `Test_Handtest` ausführen: läuft jetzt zusätzlich `modTest_Dashboard` (Testdaten in die Kopie laden,
   Dashboard-Formeln für fünf Filter gegen Referenzwerte prüfen). Protokoll `handtest_….txt` zurückschicken.
2. In deiner Mappe: Startseite → **Management-Dashboard**. Erwartet: Titel, Datenstand 31.03.2026, Zuordnungsquote
   und Datum des letzten CATS-Imports; Kacheln, Termine, drei Diagramme, Top-Listen. Keine Zelle zeigt `#NAME?`,
   `#WERT!` oder `#ÜBERLAUF!`.
3. Filter **Vertragsart** im Dropdown wählen → Kacheln, Listen und die beiden oberen Diagramme ändern sich; Filter
   leeren (Entf) → wieder alle. Dasselbe für Verantwortlich und Lieferant.
4. Wie im Ampel-Handtest Vertrag 4500000001/10 aktiv/rot setzen und neu berechnen → das Dashboard zeigt ohne
   weiteres Zutun den roten Vertrag in Kachel und Top-Risiken. Danach aufräumen.
5. **Dashboard als PDF** → Meldung mit Pfad; PDF ansehen (A4 quer, gut lesbar?).
6. Auf allen Listen (`L_…`, in Zeile 3) und auf dem Dashboard (oben rechts) gibt es die Schaltfläche
   **« Startseite** – führt zurück zur Startseite.
7. Optional: Mappe speichern, in Excel im Browser öffnen (OneDrive/SharePoint) und Filter umschalten.
   Einen Screenshot des Dashboards schicken – Layout-Feedback ist hier ausdrücklich erwünscht.

## Vertrags- und Projekt-Dashboard testen (ab Phase 8b)

1. `Test_RunAll` und `Test_Handtest` ausführen (der Dashboard-Test prüft jetzt zusätzlich 4 Verträge und
   2 Projekte gegen Referenzwerte und dass ohne Auswahl keine Fehlerwerte erscheinen).
2. Startseite → **Vertrags-Dashboard**, oben in C3 einen Vertrag wählen. Erwartet: Stammdaten, Kacheln, Burn-up
   (Ist durchgezogen, Forecast gestrichelt bis Vertragsende mit Korridor, Budget- und Soll-Linie),
   Monatsverbrauch, Prognoseverlauf, Ampel je Indikator, Tagessätze, letzte Änderungen.
3. **Vertrag bearbeiten** (oben) öffnet die Maske dieses Vertrags.
4. Im **Management-Dashboard** in den Top-Listen auf eine Vertrags-ID doppelklicken → Vertrags-Dashboard mit diesem
   Vertrag. In `L_Risiken` bzw. `L_Auslauf` Doppelklick auf eine Zeile → ebenso (früher: Maske).
5. **Projekt-Dashboard** (Startseite oder Doppelklick auf eine Projekt-ID im Vertrags-Dashboard): Projekt
   `PRJ-TEST` → Kacheln, Budgetübersicht, Verlauf, Vertragsliste; Doppelklick auf eine Vertrags-ID in der Liste
   → Vertrags-Dashboard.
6. **Als PDF** auf beiden Dashboards → Datei `Export\DB_Vertrag_<ID>_<Datenstand>.pdf` bzw. `DB_Projekt_…`.
7. Screenshots beider Dashboards schicken (Layout-Feedback).

## Mitarbeiter-Dashboard und automatische Freigabe testen (ab Phase 8c)

1. `Test_RunAll` (neu: `modTest_Freigabe`) und `Test_Handtest` (Dashboard-Test jetzt auch mit 3 Mitarbeitern und
   Datenschutz) ausführen.
2. Startseite → **Mitarbeiter-Dashboard**, in C3 „Muster, Max (…)“ wählen. Erwartet: Stammdaten, Kacheln, Diagramm
   Ist-/Soll-Stunden je Monat, Zuordnungen, Zeitleiste mit blauen Monaten. Doppelklick auf eine Vertrags-ID →
   Vertrags-Dashboard.
3. **Freigabe:** Startseite → **Offene Freigaben**. Die importierten Entwürfe stehen dort mit Grund (vermutlich
   „Kontierung … passt zu keinem Kontierungsmuster“).
4. Projekt `PRJ-TEST` öffnen, als Kontierung das PSP-Element eines Entwurfs (oder ein Muster mit `*`) eintragen und
   einen **Verantwortlichen** setzen, speichern. Erwartet: Meldung „Automatische Freigabe: n Vertrag/Verträge
   freigegeben …“; der Vertrag ist AKTIV, Projekt und Vertragsverantwortlicher sind gefüllt, in `S_Aenderung` mit
   Quelle SYSTEM. **Kennzahlen berechnen** → er wird voll bewertet.
5. Gegenprobe: einen Entwurf in der Maske von Hand auf ENTWURF lassen, aber den Status einmal ändern und zurück-
   setzen → er erscheint in „Offene Freigaben“ mit „Status wurde von Hand gesetzt“ und wird nicht mehr automatisch
   freigegeben.

## Restliche Masken und Sperre testen (ab Phase 9a)

1. `Test_RunAll` (neu: `modTest_Massnahme`, `modTest_Saison`, `modTest_Benutzer`).
2. **Maßnahmen:** Vertrags-Dashboard → **Maßnahmen** → neue Maßnahme (Titel, Verantwortlich, Fällig in 2 Wochen)
   speichern; Status „erledigt“ ohne Ergebnis wird abgelehnt. Startseite → **Maßnahmen** zeigt sie; Doppelklick
   öffnet sie wieder. Im Vertrags-Dashboard erscheint sie unter „Maßnahmen“.
3. **Folgevertrag:** Startseite → **Verlängerung / Folgevertrag** → Vertrag wählen → „Folgevertrag neu anlegen“
   mit Begründung → neuer Entwurf mit Beginn am Tag nach dem Ende, Zuordnungen übernommen, `VORGAENGER_ID` gesetzt.
   Gegenprobe „verknüpfen“: einen anderen Vertrag aus der Liste als Nachfolger wählen.
4. **Konfiguration → Feiertage:** Jahr wählen, „Fehlende Feiertage erzeugen“, einen betrieblichen Tag
   (Faktor 0,5) hinzufügen und wieder entfernen. **Saisonfaktoren:** „Aus Historie berechnen“ meldet bei den
   Testdaten „zu wenig Historie“ (richtig); einen manuellen Faktor setzen und wieder leeren.
5. **Benutzer und Rollen:** sich selbst als Administrator eintragen; einen Kollegen als Leser; versuchen, die
   eigene Rolle auf „Lesen“ zu setzen → wird abgelehnt.
6. **Sperre:** In `S_System` (Entwicklermodus) eine Zeile mit fremdem Namen und aktueller Zeit eintragen →
   „Kennzahlen berechnen“ meldet „… führt seit … einen Vorgang aus“. Zeit auf vor 3 Stunden setzen → Berechnung
   läuft und übernimmt die Sperre. Danach ist `S_System` wieder leer.

## Was ich zurückbrauche

Das Build-Protokoll und das Test-Protokoll (`tests\results\build_….txt`, `test_….txt`), als Text in den Chat
einfügen oder als Datei hochladen. Die Protokolle enthalten keine Benutzernamen und keine
vollständigen Pfade.

Erscheint stattdessen eine Meldung „**Fehler beim Kompilieren**“, brauche ich:
- den Text der Meldung,
- Modulname und markierte Zeile, also was im VBA-Editor gelb oder blau hervorgehoben ist.
Danach mit **OK** und dem Stopp-Symbol (■) im VBA-Editor beenden.

## Änderungen im VBA-Editor zurück ins Repository

Wer im VBA-Editor direkt etwas ändert, sichert das mit `Alt+F8` → `Build_ExportAll`. Das schreibt
alle Module zurück in den Repository-Ordner. `modSchema` wird dabei bewusst nicht exportiert, weil
es aus `schema/` erzeugt wird. Ohne Export überschreibt der nächste `Build_Run` die Änderungen.

## Anpassung an die echten Exporte (01.12.2026)

`modBootstrap` muss **nicht** neu importiert werden. `Build_Run` ersetzt das Spalten-Mapping (`S_ImportMapping`).

1. `Build_Run`, `Test_RunAll` (modTest_Import prüft jetzt 3 Hinweise, darunter die gelöschte Zuordnung).
2. Mit dem echten FLM-Export (nur auf dem Arbeitsrechner): Schritt 2 des Assistenten zeigt für alle Felder eine
   Spalte, u. a. Personalnummer, Geschäftspartner, Bestellmengeneinheit, Beginn GültZeitraum, Ende GültigkZeitr.,
   Organisationseinheit, Löschkz-Zuordnung. Zeilen mit `Löschkz-Zuordnung` = true erscheinen in Schritt 3 als Hinweis
   und werden nicht importiert.
3. Mit dem echten CATS-Export: Kopfzeile in Zeile 3, Datum aus „Arbeitstag“, Stunden dezimal (8,25 = 8 h 15 min),
   nur Status 30 (genehmigt).

## Jahresziele (Phase 9b)

`modBootstrap` muss **nicht** neu importiert werden. Schema 11: neue Blätter `D_Jahresziel`, `R_JahrKennzahl`,
`L_Jahresziele`, neue Spalten `JAHR_*` in `tbl_Kennzahl`, zwei neue Ampel-Schwellen.

1. `Build_Run`, **VBAProject kompilieren**, `Test_RunAll` (neu: `modTest_Jahresziel`; `modTest_Calc`/`modTest_Ampel`
   prüfen die Jahreswerte gegen die Golden Files), `Test_Handtest` (Vertrags-Dashboard: Jahresziel-Felder und
   -Tabelle), `Test_Performance` (Durchgang „Jahresziele“ in der Zeitliste, gesamt weiter < 30 s).
2. Startseite → **Jahresziele pflegen** → einen mehrjährigen Vertrag wählen. Die Tabelle zeigt alle Jahre der
   Laufzeit (Ist/Forecast aus der letzten Berechnung). Jahr eintragen → **Vorschlag nach Arbeitstagen** → Ziel
   übernehmen oder ändern → **Speichern**. Für das zweite Jahr wiederholen. Unten steht die Summe im Vergleich zum
   Budget.
3. Fehlerfälle: Jahr außerhalb der Laufzeit, dasselbe Jahr zweimal, negatives Ziel → je eine Meldung.
4. **Schließen** → Rückfrage „Jetzt neu berechnen?“ → **Ja**.
5. Startseite → **Liste Jahresziele**: der Vertrag steht mit Ziel, Ist, Forecast PT 31.12., Abweichung,
   Forecast/Ziel und nötigen PT je Arbeitstag; Ampel gelb/rot bei Über- (> 102 % / > 110 %) bzw. Unterverbrauch
   (< 95 % / < 85 %). Doppelklick öffnet die Pflege.
6. Vertrags-Dashboard für den Vertrag: Kopf „Jahresziel PT“ / „Forecast 31.12.“, unten rechts die Tabelle
   „Jahresziele“, im Ampel-Detail die Zeilen `JAHRESZIEL_UEBER` und `JAHRESZIEL_UNTER` mit Begründung.
   Button **Jahresziele** oben rechts öffnet die Pflege.

## Datenübernahme aus alter Version (Produktionsreife)

`modBootstrap` muss **nicht** neu importiert werden.

1. `Build_Run` in der bisherigen Testmappe (mit den Handtest-Daten), `Test_RunAll` (neu: `modTest_Uebernahme`).
   Mappe speichern und schließen – sie ist jetzt die „alte Version“.
2. Eine **neue, leere** Mappe unter anderem Namen bauen (`Build_Run`), öffnen.
3. Startseite → Verwaltung → **Daten aus alter Version** → Rückfrage bestätigen → die Testmappe aus Schritt 1 wählen.
4. Erwartet: Bericht mit einer Zeile je Tabelle (z. B. „tbl_Vertrag: 4 Zeilen übernommen“, „tbl_Config: … nach dem
   Abgleich“), danach die Meldung der Neuberechnung. Im Ordner `Sicherung` liegt eine Kopie „vor-Uebernahme“.
5. Vergleich mit der alten Mappe: Liste Verträge (gleiche Anzahl, gleiche Ampeln), ein Vertrags-Dashboard,
   Liste Jahresziele, Importhistorie, Maßnahmen, Benutzer; neue Vertrags-ID über „Vertrag anlegen“ setzt die
   Nummerierung fort (kein Duplikat).
6. Die alte Datei ist unverändert (Änderungsdatum im Explorer).

## Härtung für Echtdaten (Produktionsreife)

`modBootstrap` muss **nicht** neu importiert werden.

1. `Build_Run`, kompilieren, `Test_RunAll` (`modTest_Import` und `modTest_Cats` prüfen die neuen Regeln gegen die
   Golden Files), `Test_Handtest`, `Test_Performance`.
2. FLM-Handtest (Phase 4) in einer **neuen Testmappe** wiederholen: geänderte Zahlen siehe dort (6 Verträge,
   1 Fehler, 8 Hinweise). Vertrag 4500000005/10 öffnen: kein Ende, kein Budget, Status Entwurf.
3. CATS-Handtest (Phase 5a): jetzt 2 Hinweise (zusätzlich „Datei deckt den Zeitraum nicht ab“).
4. Mit den echten Exporten (Arbeitsrechner): FLM-Import – Mitarbeiter mit „Per.Sperrkenn.“ = `false` bleiben aktiv;
   Hinweise lesen (Doppelte, 31.12.9999, Währung). CATS-Import – Zeitraum prüfen, Hinweis „deckt nicht ab“ ernst nehmen.
5. Handtest **Datenübernahme** (Abschnitt oben) inkl. Bericht; zusätzlich die alte Datei dabei geöffnet lassen
   (muss funktionieren).

## CATS-Verdichtung und neue Startseite

`modBootstrap` muss **nicht** neu importiert werden. Neue Parameter `CATS_ARCHIV_BIS` (Build ergänzt ihn).

1. `Build_Run`, kompilieren, `Test_RunAll` (neu: `modTest_CatsArchiv`).
2. **Startseite:** Bereiche Monatsablauf (Import FLM, Import CATS, Offene Freigaben, Klärungsliste, CATS neu zuordnen,
   Kennzahlen berechnen), Auswertungen, Pflegen, Listen, Verwaltung – je drei Schaltflächen nebeneinander, keine
   Überlappung, jede Schaltfläche öffnet die passende Funktion. Screenshot bitte mitschicken.
3. **Verdichtung** nur in einer **Testmappe** mit den Handtest-Daten (CATS Januar–März 2026), `DATENSTAND_MANUELL`
   leer, Datenstand 31.03.2026:
   - Konfiguration → `AUFBEWAHRUNG_MONATE_EINZEL` = `1` → Verwaltung → **CATS-Buchungen verdichten**.
     Rückfrage nennt die Buchungen bis 02/2026 und die offenen Stunden → **Ja**.
   - Meldung „… Einzelbuchungen bis 02/2026 verdichtet“; `D_CATS` enthält nur noch Märzbuchungen,
     `D_CATS_Monat` weiterhin Januar bis März, `S_Config` `CATS_ARCHIV_BIS` = 202602.
   - Kennzahlen berechnen: Ist-Werte der Verträge unverändert (Liste Verträge vorher/nachher vergleichen).
   - **CATS neu zuordnen:** Januar/Februar in `D_CATS_Monat` bleiben unverändert.
   - `cats_handtest.xlsx` erneut importieren (Zeitraum 01.01.–31.03.): Hinweis „… Buchungen liegen in bereits
     verdichteten Monaten (bis 02/2026)“; nur die Märzbuchungen werden ersetzt.
   - Erneut verdichten → „nichts zu verdichten“.

## Verantwortlich-Filter, Jahresziel-Auswertung, Zuordnungsregeln, Personalnummer (Pilot-Rückmeldungen)

`modBootstrap` muss **nicht** neu importiert werden. Schema 12 (neues Blatt `L_Regeln`).

1. `Build_Run`, kompilieren, `Test_RunAll`, `Test_Handtest` (Management-Variante „VERANTW_DREI“, Jahresverlauf
   im Vertrags-Dashboard, Kennzahlen „Jahresziele“ im Management-Dashboard).
2. **Management-Dashboard:** Dropdown „Verantwortlich“ listet die Vertragsverantwortlichen (sonst den des Projekts);
   Auswahl filtert. Zeile 12 „Jahresziele <Jahr>“ mit Ziel, Forecast, Forecast/Ziel, Unterverbrauch, Überschreitung.
3. **Vertrags-Dashboard** für einen Vertrag mit Jahresziel: Seite 3 „Jahresziel – Verlauf im Kalenderjahr“ mit
   Ist-, Forecast-, Ziel- und Soll-Linie; Text daneben „Forecast 31.12.: … PT (… %)“. Ohne Ziel: Hinweis.
4. **Zuordnungsregeln:** Startseite → Pflegen → Zuordnungsregeln → Liste aller Regeln. Doppelklick → Maske
   „Zuordnungsregel ändern“ mit geladener Regel; Zeitraum oder Ziel ändern → „Regel speichern“ → Meldung „Regel …
   geändert“ (gleiche ID), Neuzuordnung läuft. „Neue Regel“ und „Regel löschen“ prüfen.
5. **Personalnummer (Admin):** internen Mitarbeiter öffnen – Personalnummer ist änderbar (Hinweis darunter);
   ändern → Speichern → Rückfrage „CATS neu zuordnen?“ → Ja. Externer Mitarbeiter: Nummer weiter gesperrt.

## Jahresziele je Mitarbeiter, täglich

`modBootstrap` muss **nicht** neu importiert werden. Schema 13 (Blätter `D_MaJahresziel`, `R_MaJahr`, `L_MaJahresziele`).

1. `Build_Run`, kompilieren, `Test_RunAll` (`modTest_Calc` prüft `MA_JAHR` gegen die Referenz, `modTest_Jahresziel`
   die Prüfregeln), `Test_Handtest` (Mitarbeiter-Dashboard Zeile 10), `Test_Performance`.
2. Startseite → Pflegen → **Jahresziele Mitarbeiter pflegen** → Person wählen → Jahr 2026, Ziel PT → Speichern →
   Schließen → „Jetzt neu berechnen?“ → Ja. Für eine interne und eine externe Person.
3. Startseite → Auswertungen → **Jahresziele Mitarbeiter**: je Person Ziel, Ist PT (inkl. laufendem Monat), Soll bis
   Stichtag, Vorsprung/Rückstand, Hochrechnung 31.12., Forecast/Ziel, nötige PT/AT, Tempo, letzter Buchungstag.
   Plausibilität: Ist PT = Summe der CATS-Buchungen der Person im Jahr in `D_CATS` (ohne IGNORIEREN), geteilt durch
   Std/PT. Doppelklick öffnet die Pflege.
4. Mitarbeiter-Dashboard: Zeile 10 Jahresziel, Ist bis heute, Hochrechnung, Forecast/Ziel, Ampel.
5. Neuen CATS-Export (z. B. von heute) importieren: Liste aktualisiert sich nach der automatischen Neuberechnung,
   Spalte „Letzter Buchungstag“ rückt vor.

## Jahresziele nur je Person – Anzeige im Vertrags- und Management-Dashboard

`modBootstrap` muss **nicht** neu importiert werden. Schema 14 (Blatt `R_MaJahrMonat`).

1. `Build_Run`, kompilieren, `Test_RunAll`, `Test_Handtest` (Vertrag C01: Person M2 mit Ziel 30 PT, Kennzahlen Zeile 9/93,
   Jahresverlauf; Management Zeile 12 aus den Personenzielen).
2. Startseite: unter Pflegen „Jahresziele pflegen“ (Person wählen), unter Auswertungen „Jahresziele“ (Liste je Person).
   Die bisherigen Vertrags-Jahresziele sind dort nicht mehr.
3. Vertrags-Dashboard für einen Vertrag, dessen Person ein Ziel hat: Kopf „Jahresziel Person PT“ und „Hochrechnung 31.12.“;
   Seite 3 Ist bis Stichtag, Soll, Vorsprung/Rückstand, nötig PT/AT, letzter Buchungstag (inkl. laufendem Monat) und
   Diagramm. Button „Jahresziele“ öffnet die Pflege der Person. Vertrag ohne Person/Ziel: Hinweistext.
4. Management-Dashboard Zeile 12: Summen über alle Personen mit Ziel.

## Jahresziele je Vertrag und Person (ersetzt die beiden vorigen Abschnitte zu Jahreszielen)

`modBootstrap` muss **nicht** neu importiert werden. Schema 15.

1. `Build_Run` in der **Pilotmappe**. Im Build-Protokoll steht ggf. „INFO: Jahresziele: … übernommen … nicht eindeutig“
   – nicht eindeutige Altziele bitte von Hand neu pflegen. Kompilieren, `Test_RunAll`, `Test_Handtest`, `Test_Performance`.
2. Startseite → Pflegen → **Jahresziele pflegen** → externen Vertrag wählen: Person ist vorbelegt → Jahr 2026, Ziel PT →
   Speichern. Dann deinen **internen Vertrag**: je Person ein Ziel. Schließen → neu berechnen.
3. Startseite → Auswertungen → **Jahresziele**: je Vertrag und Person Ist (inkl. laufendem Monat), Soll, Vorsprung/
   Rückstand, Hochrechnung (Jahr) und (4 Wochen), Ziel erreicht in %, nötig PT/AT, offene PT, letzter Buchungstag.
   Kontrolle: Ist = Summe der Buchungen der Person mit diesem Vertrag in `D_CATS` im Jahr (Spalte PT).
4. Vertrags-Dashboard des internen Vertrags: Kopf Summe beider Ziele; Seite 3 Tabelle mit beiden Personen, Diagramm.
5. Mitarbeiter-Dashboard einer Person, Management-Dashboard Zeile 12 (Filter ändern → Werte ändern sich).
