# Teil A – Analyse, fehlende Anforderungen, Verbesserungen

Kapitel 1–3 des Konzepts. Verweise auf andere Kapitel: siehe [README](../README.md).

---

## 1. Kritische Analyse der Anforderungen

Die Anforderungen sind fachlich gut motiviert, enthalten aber einige Annahmen, die in einem realen
SAP-Umfeld **nicht** zutreffen. Werden sie nicht geklärt, liefert die Anwendung zwar Zahlen, aber falsche.
Die folgenden Punkte sind nach Auswirkung sortiert.

### 1.1 Das Kernproblem: Die Zuordnung CATS-Buchung → Vertrag ist nicht trivial

Die Anforderung geht implizit davon aus, dass jede CATS-Stunde eindeutig einem Vertrag gehört.
In SAP ist das nicht so:

| Situation in SAP | Folge |
|---|---|
| Interne MA buchen in CATS auf **PSP-Element / Auftrag / Kostenstelle** (Empfängerobjekt), nicht auf einen Vertrag | Vertragsbezug muss abgeleitet werden (Person + Projekt + Datum) |
| Externe buchen – falls überhaupt in CATS – häufig mit **Bestellnummer/-position** (CATS für Fremdleistung → Leistungserfassungsblatt) | Hier ist die Zuordnung eindeutig, sofern die Bestellnummer im Export enthalten ist |
| Externe buchen oft **gar nicht in CATS**, sondern Leistung wird über Leistungserfassungsblatt (ML81N) oder Rechnung erfasst | CATS-Import liefert dann für Externe **keine** Daten |
| Ein MA hat zeitlich überlappende Verträge auf demselben Projekt (z. B. Altvertrag + Anschlussvertrag) | Mehrdeutigkeit, die Regeln braucht |

**Konsequenz:** Die Anwendung braucht eine **explizite Zuordnungslogik mit Regelkaskade** und einen
**Klärungsvorrat** für nicht zuordenbare Stunden (siehe Kap. 12). Ohne das wären alle Kennzahlen
stillschweigend zu niedrig – das gefährlichste Fehlerbild, weil es Entwarnung signalisiert.

> **Geklärt (K1):** Externe buchen in CATS **auf PSP-Elemente**. Der CATS-Export enthält zusätzlich die
> Spalten Einkaufsbeleg/Position. Wo sie gefüllt sind, ist die Zuordnung eindeutig (R1, Kap. 12.4).
> Folgen: (1) Die stärkste verfügbare Evidenz ist **Person + PSP-Element + Datum** – das PSP-Element
> der Bestellposition (aus der FLM-Auswertung, Kap. 11.5) wird deshalb im Vertrag gespeichert und ist die
> Hauptregel für Buchungen ohne Bestellbezug (Kap. 12.4). (2) Externe haben in CATS eine Personalnummer – diese muss
> im Mitarbeiterstamm gepflegt sein (Pflichtfeld bei CATS-relevanten MA). (3) Ein separater
> Leistungsnachweis-Import ist nicht nötig.

### 1.2 „Vertrag“ bedeutet für Interne und Externe etwas völlig anderes

- **Extern:** Vertrag = SAP-Bestellung (ggf. Abruf aus einem Kontrakt/Rahmenvertrag) mit Lieferant,
  Tagessatz, Mengenobergrenze. Kosten entstehen real (Rechnung).
- **Intern:** Es gibt keine Bestellung und keinen Lieferanten. Es gibt bestenfalls eine
  **Beauftragung/Ressourcenzusage** (z. B. „MA X arbeitet 60 % für Projekt Y bis 31.12.“) und einen
  internen **Verrechnungssatz** (Leistungsart-Tarif, KP26). Kosten sind kalkulatorisch.

**Empfehlung:** Ein gemeinsames Objekt „Vertrag“ mit dem Attribut **Vertragsart**
(`EXTERN_DL`, `EXTERN_ANUE`, `EXTERN_WERK`, `INTERN_BEAUFTRAGUNG`) – aber mit unterschiedlichen
Pflichtfeldern und Ampelregeln je Art. Begründung: Ein einheitliches Objekt hält Dashboards und
Berechnung einfach; getrennte Objekte würden jeden Report verdoppeln.

### 1.3 Ein Vertrag kann mehrere Mitarbeiter haben (n:m)

Gefordert ist „ein Mitarbeiter kann mehrere Verträge besitzen“. In der Praxis gilt auch umgekehrt:
Eine Bestellung über 400 PT „Entwicklerleistung“ wird oft von **zwei oder drei Personen** des Lieferanten
erbracht, und Personen werden während der Laufzeit ausgetauscht.

**Empfehlung:** Zuordnungstabelle `Vertragszuordnung` (Vertrag × Mitarbeiter × Gültigkeit × optionales
PT-Kontingent). Das kostet im Datenmodell eine Tabelle mehr, verhindert aber, dass Anwender Verträge
künstlich duplizieren („Vertrag 4711-A, 4711-B“) und damit Budgets doppelt zählen.

> **Geklärt (K3, Fachbereich 03.12.2026):** Ein Vertrag ist die **Bestellposition**; jede Position gehört genau
> einer Person (F4). Ursprüngliche Fragestellung: Ob „Vertrag“ fachlich einer Bestellposition, einer Bestellung
> oder einem Kontrakt mit Abrufen entspricht. **Entscheidung:** Das Tool speichert Verträge auf
> der **feinsten Ebene (Bestellposition)** und bündelt sie optional über eine **Vertragsgruppe**
> (z. B. alle Positionen einer Bestellung oder alle Abrufe eines Kontrakts). Begründung: Aus
> Positionen lässt sich jede gröbere Sicht summieren – umgekehrt geht das nicht. Der Vertragsimport
> zeigt in der Vorschau eine Strukturanalyse (Kap. 11.3), aus der sich die richtige Bündelung ablesen
> lässt.

### 1.4 Redundante bzw. unscharfe Budgetattribute

Gefordert sind sowohl *Vertragsbudget PT / EUR* als auch *Maximale PT / Maximale Kosten* sowie
*Tagessatz*. Mathematisch ist EUR = PT × Tagessatz, d. h. drei Felder hängen voneinander ab.

**Empfehlung – klare Semantik:**

| Feld | Bedeutung |
|---|---|
| `Budget_PT` | Beauftragte (bestellte) Menge – Basis für Verbrauch und Forecast |
| `Budget_EUR` | Bestellwert (aus SAP) – führend für EUR-Ampel |
| `Max_PT` / `Max_EUR` | Vertragliche **Obergrenze inkl. Optionen** (z. B. +20 % Option) – relevant für „wird der Vertrag überzogen?“ |
| `Tagessatz` | Nicht im Vertragskopf, sondern in einer **Konditionstabelle mit Gültigkeit**, weil Tagessätze sich durch Preisgleitklauseln/Verlängerungen ändern |

Plausibilitätsprüfung: `|Budget_PT × Tagessatz − Budget_EUR| > Toleranz` → Warnung (nicht Fehler,
da Nebenkosten/Reisekosten enthalten sein können).

### 1.5 PT ist keine SAP-Einheit, sondern eine Definition

CATS liefert **Stunden**. Wie viele Stunden ein PT sind, ist vertragsabhängig (8,0 h; 7,8 h; 8,5 h …),
und manche Lieferanten rechnen stundengenau ab.

**Empfehlung:** `Stunden_je_PT` als Vertragsattribut mit globalem Default (Konfiguration).
Abrechnungseinheit (`TAG` / `STUNDE`) als Vertragsattribut. Sonst entstehen systematische Abweichungen
von 2–6 % gegenüber der Lieferantenrechnung – genau in der Größenordnung der Ampel-Toleranzen.

### 1.6 „Verbrauchte EUR“ ist doppeldeutig

- **Berechnet:** CATS-PT × Tagessatz (zeitnah, aber kalkulatorisch)
- **Ist laut SAP:** Rechnungseingänge / Leistungserfassungsblätter gegen die Bestellung (verzögert um
  4–8 Wochen, aber rechtlich maßgeblich)

**Empfehlung MVP:** Berechnete EUR (zeitnah, für Steuerung). **V2:** Abgleich mit SAP-Bestellentwicklung
(Bestellentwicklung „Noch zu berechnen“/„Berechnet“ – Quelle noch zu klären, da ME2N nicht verfügbar) und Ausweis der Differenz. Begründung: Steuerung braucht
Zeitnähe; Buchhaltung braucht Rechtsverbindlichkeit – beides zu zeigen schafft Vertrauen.

### 1.7 Stichtag statt „heute“

Alle Kennzahlen müssen sich auf einen **Datenstand** (= Ende des letzten vollständig importierten
CATS-Zeitraums) beziehen, nicht auf `HEUTE()`. Sonst gilt am 20. eines Monats: 20 Tage Laufzeit sind
vergangen, aber 0 Stunden importiert → Verbrauch wirkt zu niedrig, Forecast zu optimistisch.

Zusätzlich: CATS-Daten des laufenden Monats sind unvollständig (Nachbuchungen, Genehmigungen ausstehend).
Durchschnittswerte daher **nur aus abgeschlossenen Monaten** berechnen.

### 1.8 Planwerte fehlen – „erbringen MA die geplanten Leistungen?“ ist so nicht beantwortbar

Es gibt in den Anforderungen keinen **Plan** (Soll-Verlauf). Ohne Plan kann man nur Ist gegen Budget
vergleichen, nicht Ist gegen „sollte jetzt stehen“.

**Empfehlung:** Default-Soll = Budget **linear über Arbeitstage** verteilt (kein Pflegeaufwand).
Optional manueller Monatsplan je Vertrag (V2). Daraus ergibt sich der **Burn-Index**
(Verbrauch % / Zeitfortschritt %), der aussagekräftiger ist als „Verbrauch > 80 %“ (siehe 1.10).

### 1.9 Kalender fehlt

Ein Forecast über **Kalendertage** ist im Dezember oder in Monaten mit vielen Feiertagen systematisch
falsch. Benötigt: Arbeitstagskalender mit Feiertagen (Bundesland konfigurierbar).

### 1.10 Ampelbeispiel „Budgetverbrauch > 80 % = Gelb“ ist fachlich problematisch

Ein Vertrag, der nach 85 % Laufzeit 82 % verbraucht hat, ist **perfekt im Plan** – würde aber gelb.
Ein Vertrag, der nach 20 % Laufzeit 60 % verbraucht hat, ist hochkritisch – wäre aber grün.

**Empfehlung:** Die absolute Schwelle beibehalten (Anwender erwarten sie), aber **zusätzlich** den
relativen Burn-Index und den Forecast bewerten. Die Gesamtampel ergibt sich aus mehreren Indikatoren
(Kap. 14). Ampeln auf Basis absoluter Schwellen erzeugen sonst viele Fehlalarme, und Fehlalarme
führen in der Praxis dazu, dass Ampeln ignoriert werden.

### 1.11 Unterausschöpfung ist ebenfalls ein Risiko

Die Anforderungen betrachten nur Überschreitung. In der Praxis ebenso relevant:

- Gebundenes Budget, das anderweitig fehlt (Budgetfreigabe zum Jahresende verpasst)
- Lieferant liefert nicht (Ressource nicht verfügbar)
- Ggf. Mindestabnahmemengen im Rahmenvertrag

→ Indikator „Forecast < X % des Budgets“ als Gelb (Kap. 14).

### 1.12 Verlängerung: Das Vertragsende ist das falsche Datum

Managementfrage 7/8 („laufen in 30/60/90 Tagen aus“) ist richtig, aber für die Steuerung zu spät.
Entscheidend ist der **späteste Entscheidungstermin**:

```
Entscheidungstermin = Vertragsende − Kündigungsfrist − Beschaffungsvorlauf
```

Ein Beschaffungsvorgang (Bedarfsanforderung → Freigabe → Bestellung) dauert in Konzernen oft 4–8 Wochen.
Bei 3 Monaten Kündigungsfrist ist ein Vertrag mit 120 Tagen Restlaufzeit bereits **rot**.

### 1.13 Datenschutz und Mitbestimmung (kritisch!)

„Ob Mitarbeiter die geplanten Leistungen erbringen“ und „welche Mitarbeiter sind kritisch“ ist für
**interne** Mitarbeiter eine **Leistungs- und Verhaltenskontrolle** mittels technischer Einrichtung.
Das ist nach **§ 87 Abs. 1 Nr. 6 BetrVG mitbestimmungspflichtig** (Betriebsrat) und
datenschutzrechtlich relevant (DSGVO / BDSG § 26: Zweckbindung, Erforderlichkeit, Löschfristen).
Eine Excel-Datei auf SharePoint mit personenbezogenen Stundenauswertungen fällt eindeutig darunter.

**Empfehlung:**
- Vor Produktivsetzung Betriebsrat und Datenschutzbeauftragten einbinden (ggf. existiert eine
  Betriebsvereinbarung zu CATS, die den Zweck begrenzt).
- Begriff „kritischer Mitarbeiter“ ersetzen durch „Mitarbeiter mit kritischen Verträgen“ –
  Gegenstand der Bewertung ist der **Vertrag/das Budget**, nicht die Person.
- Konfigurierbare Option, interne MA nur aggregiert (je Projekt/OE) auszuwerten.
- Löschkonzept: CATS-Einzelbuchungen nach X Monaten auf Monatsaggregate verdichten.

*(Hinweis: Dies ist eine fachliche Einschätzung, keine Rechtsberatung.)*

### 1.14 Arbeitnehmerüberlassung / Scheinselbstständigkeit

Bei Externen sind **Einsatzdauern über Vertragsgrenzen hinweg** relevant
(AÜG-Überlassungshöchstdauer 18 Monate bei ANÜ; Indiz für Scheinselbstständigkeit bei
Dienst-/Werkverträgen mit Dauereinsatz). Eine Vertragsüberwachung, die Externe über Jahre zeigt, aber
das nicht meldet, verfehlt ein reales Compliance-Risiko. → optionaler Indikator „kumulierte Einsatzdauer“.

### 1.15 Technische Annahmen, die kritisch zu prüfen sind

| Annahme | Realität | Konsequenz |
|---|---|---|
| „Datei auf SharePoint“ | **VBA läuft nicht in Excel im Browser.** Viele Manager öffnen Dateien im Browser. | Dashboards müssen **ohne VBA lesbar** sein (Formeln/Werte, keine Button-Logik zum Anzeigen) |
| Gemeinsames Arbeiten | Co-Authoring + VBA-Schreibzugriffe = Konflikte, AutoSave speichert halbfertige Importe | **Single-Writer-Prinzip** (ein Datenverantwortlicher schreibt), AutoSave während VBA-Läufen aus |
| Makros „laufen einfach“ | Seit 2022 blockiert Office Makros aus Internet-Quellen (Mark-of-the-Web); SharePoint-Zone hängt von Richtlinie ab | **Digitale Signatur** des VBA-Projekts (Firmen-PKI) oder vertrauenswürdiger Speicherort klären – sonst scheitert der Rollout |
| `ThisWorkbook.Path` | Liefert auf SharePoint eine `https://`-URL | Keine relativen Dateipfade; Importdateien immer per Dateidialog |
| „Benutzer arbeiten nie in Tabellen“ | UserForm-Listen sind Excel-Autofilter deutlich unterlegen (Sortieren, Filtern, Kopieren) | **Hybrid:** Schreiben nur über Formulare, **Lesen/Filtern** in geschützten Listenblättern |
| Excel-Blattschutz als Zugriffsschutz | Blattschutz ist in Sekunden umgehbar | Echter Zugriffsschutz nur über SharePoint-Berechtigungen |
| Windows/Mac | `Scripting.Dictionary`, `ADODB.Stream`, `FileDialog` u. a. nicht/anders auf Mac | **Plattform festlegen: Excel 365 für Windows** |

---

## 2. Fehlende Anforderungen

Die folgende Liste ist nach MVP-Relevanz priorisiert (M = Muss für 1.0, S = Soll, K = Kann/V2).

### 2.1 Fachlich

| # | Anforderung | Prio | Begründung |
|---|---|---|---|
| F1 | Definition PT (Stunden je PT, Abrechnungseinheit) je Vertrag | M | Siehe 1.5 |
| F2 | n:m-Zuordnung Mitarbeiter ↔ Vertrag mit Gültigkeit | M | Siehe 1.3 |
| F3 | Regelkaskade CATS → Vertrag + Klärungsvorrat | M | Siehe 1.1 |
| F4 | Datenstand/Stichtag-Konzept | M | Siehe 1.7 |
| F5 | Arbeitstagskalender mit Feiertagen | M | Siehe 1.9 |
| F6 | Entscheidungstermin (Kündigungsfrist + Beschaffungsvorlauf) | M | Siehe 1.12 |
| F7 | Tagessatz mit Gültigkeitszeitraum (Konditionen) | M | Preisänderungen bei Verlängerung |
| F8 | **Forecast-Snapshots** je Datenstand | M | „Prognoseverlauf“ ist **nachträglich nicht rekonstruierbar** – muss ab Tag 1 gespeichert werden |
| F9 | Vertragsnachträge/Budgetänderungen mit Historie | S | Budgettrend, Nachvollziehbarkeit von Aufstockungen |
| F10 | Manueller Forecast-Override mit Begründung und Ablaufdatum | S | Fachwissen („MA geht ab März in Elternzeit“) schlägt jede Statistik |
| F11 | Maßnahmen zu roten Verträgen (Was, Wer, Bis wann, Status) | S | Eine Ampel ohne Maßnahmenverfolgung ändert nichts |
| F12 | Unterausschöpfungs-Indikator | S | Siehe 1.11 |
| F13 | Plan-/Soll-Verlauf (Default linear, optional manuell) | S | Siehe 1.8 |
| F14 | Datenqualitäts-Status („nicht bewertbar“ = grau) | M | Kein CATS-Eintrag bei aktivem Vertrag ist ein Datenproblem, kein grünes Signal |
| F15 | Kumulierte Einsatzdauer Externer (AÜG) | K | Siehe 1.14 |
| F16 | Abgleich berechnete EUR vs. SAP-Rechnungen | K | Siehe 1.6 |
| F17 | Projektbudget vs. Summe Vertragsbudgets | S | Projekt kann trotz grüner Verträge überbucht sein |
| F18 | Verfügbarkeit/Abwesenheit (Urlaub, Austritt) im Forecast | S | Austrittsdatum begrenzt Forecast; Urlaube über Saisonalität |

### 2.2 Nicht-funktional / Betrieb

| # | Anforderung | Prio | Begründung |
|---|---|---|---|
| N1 | Rollenmodell (Admin, Datenpflege, Leser) | M | Wer darf importieren / Konfiguration ändern |
| N2 | Änderungsprotokoll für alle manuell gepflegten Felder (wer, wann, alt, neu) | M | Revisionssicherheit, Vertrauen in Zahlen |
| N3 | Import-Rollback | M | Fehlimporte passieren – SharePoint-Versionsverlauf + Import-ID genügen im MVP |
| N4 | Mengengerüst (Anzahl MA, Verträge, CATS-Zeilen/Jahr) | M | Entscheidet über Performance-Design. **Annahme:** ≤ 500 MA, ≤ 1.500 Verträge, ≤ 150.000 CATS-Zeilen/Jahr |
| N5 | Antwortzeiten (Import < 60 s, Neuberechnung < 30 s, Formular < 1 s) | S | Akzeptanz |
| N6 | Versions- und Update-Konzept für den Code | M | Neue Programmversion ohne Datenverlust |
| N7 | Fehlerprotokoll (Log-Tabelle) | M | Support ohne Bildschirmfreigabe |
| N8 | Lösch-/Aufbewahrungskonzept (DSGVO) | M | Siehe 1.13 |
| N9 | Makrosignatur / Trust Center Policy | M | Siehe 1.15 |
| N10 | Lesbarkeit in Excel im Browser | M | Siehe 1.15 |
| N11 | Dokumentation (Anwender-, Admin-, Entwicklerhandbuch) | S | Bus-Faktor: Excel-Tools sterben, wenn der Entwickler geht |
| N12 | Sprache/Gebietsschema (Dezimalkomma, Datumsformat) | M | SAP-Exporte sind gebietsschemaabhängig |

---

## 3. Vorschläge zur Verbesserung

Jeder Vorschlag mit Begründung für das reale Unternehmensumfeld.

### V1 – Feldhoheit SAP vs. Excel explizit festlegen
Jedes Feld bekommt eine **Quelle**: `SAP` (nur per Import änderbar, in Formularen gesperrt),
`EXCEL` (nur im Tool gepflegt) oder `CALC` (berechnet, nie editierbar).
**Warum:** Verhindert den Klassiker, dass jemand das Enddatum in Excel korrigiert und der nächste
Import es überschreibt (oder schlimmer: nicht überschreibt und SAP und Excel auseinanderlaufen).
SAP bleibt führend – das wird technisch erzwungen, nicht nur organisatorisch vereinbart.

### V2 – Berechnung in VBA, Darstellung in Formeln
Die Kennzahlen- und Forecast-Engine läuft in VBA und schreibt Ergebnisse als **Werte** in eine
Ergebnistabelle. Dashboards lesen diese Tabelle mit Excel-365-Formeln (`FILTER`, `SORTBY`, `XVERWEIS`).
**Warum:**
- Dashboards funktionieren **auch in Excel im Browser** (kein VBA nötig zum Ansehen/Filtern über Dropdowns).
- Komplexe Logik (Regelkaskade, Saisonalität) ist in VBA testbar und nachvollziehbar; in Formeln wäre
  sie ein nicht wartbares Monster.
- Performance: Keine tausenden volatilen Formeln über 150.000 CATS-Zeilen.

### V3 – Hybrid-Bedienkonzept statt „nie in Tabellen“
Schreiben nur über UserForms (Validierung, Protokoll). Lesen in **geschützten Listenblättern mit
Autofilter**. Doppelklick auf eine Zeile öffnet das passende Formular.
**Warum:** Controller wollen filtern, sortieren, nach Excel kopieren. Das in UserForm-ListBoxen
nachzubauen ist teuer und schlechter.

### V4 – Single-Writer-Prinzip
Nur Personen mit Rolle `ADMIN`/`PFLEGE` schreiben; Import und Neuberechnung nur durch eine Person
gleichzeitig (Sperrvermerk in der Datei mit Benutzer + Zeitstempel). Alle anderen lesen – gern im Browser.
**Warum:** Co-Authoring und VBA-Massenschreibvorgänge vertragen sich nicht; ein Sperrvermerk ist
einfach und verständlich.

### V5 – Forecast-Snapshots ab Tag 1
Nach jeder Neuberechnung werden die Kern-Forecastwerte je Vertrag mit Datenstand gespeichert.
**Warum:** Prognoseverlauf, Forecast-Genauigkeit und „seit wann ist der Vertrag rot?“ sind nur so
beantwortbar. Kosten: wenige tausend Zeilen pro Jahr.

### V6 – Entscheidungstermin statt Vertragsende als Steuerungsgröße
Siehe 1.12. Liste „Verlängerungsentscheidungen fällig“ statt nur „läuft aus“.

### V7 – Mehrdimensionale Ampel mit Begründungstext
Jede Ampel trägt ihre Gründe als Text („Forecast +14 % über Budget; Entscheidung fällig in 12 Tagen“).
**Warum:** Eine rote Ampel ohne Begründung erzeugt Rückfragen; mit Begründung erzeugt sie Handlung.

### V8 – Grau = „nicht bewertbar“
Fünfte Farbe neben Grün/Gelb/Rot: grau für fehlende Daten (kein Tagessatz, keine Buchungen trotz aktivem
Vertrag, nicht zugeordnete Stunden > Schwelle).
**Warum:** Ehrlichkeit über Datenqualität. Grün bei fehlenden Daten ist ein Vertrauenskiller.

### V9 – Import über Spaltennamen-Mapping, nicht Spaltenposition
SAP-Exporte ändern sich mit Layout-Varianten, Sprache und Release. Ein konfigurierbares Mapping
(`SAP-Spaltenüberschrift → internes Feld`) entkoppelt das Tool vom Exportlayout.

### V10 – Reproduzierbarer Build aus Quelltext
Struktur (Blätter, Tabellen, Spalten) wird aus einer Schemadefinition per Installer-Makro erzeugt;
VBA-Module liegen als Textdateien im Git-Repository.
**Warum:** Versionierbarkeit, Code-Review, Updates ohne Datenmigration per Hand, und es ist die
Voraussetzung dafür, dass Claude Code sinnvoll mitentwickeln kann (Kap. 20).

### V11 – Daten-Update statt Code-Update
Neue Programmversionen werden als neue Datei verteilt; ein Migrationsmakro übernimmt die Datentabellen
aus der alten Datei (tabellenweise, spaltennamenbasiert).
**Warum:** Code und Daten liegen in einer Datei (SharePoint-tauglich, eine URL), aber Updates bleiben
beherrschbar. Die Alternative „Frontend + separate Datendatei“ ist auf SharePoint fragil
(Pfade, Authentifizierung, gleichzeitige Sperren).

### V12 – Strategischer Hinweis
Excel/VBA ist hier die **richtige Übergangslösung** unter den genannten Restriktionen. Mittelfristig
(Kap. 18/19) sollte geprüft werden, ob SAP-Standard (z. B. Projektsystem-Reporting, SAP Analytics Cloud)
oder Microsoft Power Platform (SharePoint-Listen + Power BI) verfügbar werden. Das Datenmodell ist
bewusst so geschnitten, dass es 1:1 in eine Datenbank migrierbar ist.
