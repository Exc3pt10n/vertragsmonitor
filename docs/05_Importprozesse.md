# Teil E – Importprozesse

Kapitel 11 (SAP-Verträge) und 12 (SAP-CATS).

## Gemeinsames Importgerüst

Beide Importe folgen demselben 8-Schritt-Ablauf. *Begründung:* Ein einheitlicher Ablauf ist für
Anwender vorhersehbar und im Code als gemeinsames Interface (`ISapImporter`) umgesetzt.

```
1 Datei wählen ─► 2 Lesen ─► 3 Spalten mappen ─► 4 Parsen/Validieren ─► 5 Abgleich/Vorschau
      ─► 6 Bestätigung ─► 7 Commit (Sperre, AutoSave aus) ─► 8 Protokoll + Neuberechnung
```

### Robustes Parsen von SAP-Exporten (`modParse`)

| Problem | Lösung |
|---|---|
| Zahlen `1.234,56`, `1,234.56`, `1234.56` | Dezimaltrennzeichen je Mapping-Format (`ZAHL_DE`, `ZAHL_EN`); Fallback-Heuristik: letztes Trennzeichen mit ≤ 2 Nachkommastellen = Dezimal |
| SAP-Minus nachgestellt: `120,00-` | Format `ZAHL_SAP` |
| Datum `31.12.2026`, `20261231`, Excel-Seriennummer | Format `DATUM_DE`, `DATUM_SAP`, automatische Erkennung echter Datumswerte bei XLSX |
| Führende Nullen (PERNR `00012345`, LIFNR) | Immer als Text lesen; Normalisierung: führende Nullen **entfernen** für Vergleich, Original speichern | 
| Leerzeichen, geschützte Leerzeichen, Tabulatoren | `Trim` + Ersetzen von `Chr(160)` |
| Kopfzeilen nicht in Zeile 1 (SAP-Listenausgabe mit Titelzeilen) | Kopfzeile = erste Zeile, in der ≥ 50 % der Pflicht-Quellspalten gefunden werden |
| Summenzeilen/Zwischensummen in Exporten | Zeilen ohne Schlüsselfeld werden als Warnung übersprungen |
| UTF-8 vs. ANSI | Zeichensatz-Erkennung über BOM, sonst Config `CSV_CHARSET` |

---

## 11. Importprozess SAP-Verträge

### 11.1 Quellen in SAP – Stand nach Sichtung der Exporte (01.12.2026)

| Quelle | Inhalt | Rolle im Tool |
|---|---|---|
| **„Fremdleistungsmanagement Zuordnungen“** (FLM) | Person × Bestellposition: Personalnr, Einkaufsbeleg/Position, Lieferant, Kurztext, Bestellnettopreis, Bestellmenge (STD), Gültigkeiten, PSP-Element, Leistungsart | **Hauptquelle für Verträge, externe Mitarbeiter und Zuordnungen** (Kap. 11.5) |
| **CATS-Export** (`EXPORT_…xlsx`) | Einzelbuchungen mit Datum, Menge + Einheit, Kontierung (Empf.), Leistungsart, **Einkaufsbeleg/Position**, Status | Ist-Verbrauch (Kap. 12) |
| **Abrechnungsbeleg „SD_<Belegnr>_<Datum>“** (vermutlich aus ZDP90) | Je Person, Tag und PSP: Stunden, zu fakturierende/zurückgestellte/abgesagte Stunden, Leistungsmonat, **Stundensatz, Nettowert**, PSP-Element empfangend/abgehend | Siehe 11.6 – vermutlich Abrechnungs- bzw. Erlösseite, nicht Vertragsstamm |

**Einordnung ZDP90:** Im SAP-Standard ist **DP90 die aufwandsbezogene Fakturierung**: Aus
zurückgemeldeten Stunden entstehen Fakturaanforderungen (SD-Belege). ZDP90 ist sehr wahrscheinlich
eine kundeneigene Variante davon. Der Dateiname `SD_<Belegnummer>_<Datum>` und die Spalten
(„Zu fakt. Std.“, „Stundensatz“, „Nettowert“) passen dazu. **Zu bestätigen (K11).** Ist das so,
liefert ZDP90 keine Vertragsstammdaten. Verträge kommen dann aus der FLM-Auswertung.

- Der Import ist **nicht an eine Transaktion gebunden**. Er arbeitet ausschließlich über das
  Spaltenmapping (`tbl_ImportMapping`), also über Spaltenüberschriften (Kap. 3, V9).
- Feldbedarf und Rückfallebenen für einen reinen Vertragsimport stehen in 11.2. Sie bleiben gültig,
  falls später doch eine Bestellliste verfügbar wird.

**Wichtig:** Eine SAP-Bestellung enthält meist **keine Person** und **keine Kündigungsfrist**. Der
Import liefert das „Gerüst“ (Kopf-/Positionsdaten, Werte); Anreicherung (MA, Fristen, Optionen)
erfolgt im Tool. Das ist bewusst so – siehe Feldhoheit (Kap. 3, V1).

### 11.2 Feldbedarf und Rückfallebenen

Checkliste zum Abgleich mit einem ZDP90-Export. Die Spalte „SAP-Feld“ dient nur der Orientierung:
Liefert ZDP90 ein Feld unter anderem Namen, wird das im Mapping hinterlegt.

| Zielfeld | Bedarf | SAP-Feld (Orientierung) | Wenn ZDP90 das Feld nicht liefert |
|---|---|---|---|
| SAP_EBELN | **Muss** | EKPO-EBELN (Bestellnummer) | Kein Abgleich mit SAP möglich → ZDP90 ist als Quelle ungeeignet, Rückfall auf manuelle Vertragspflege |
| SAP_EBELP | Soll | EKPO-EBELP (Position) | Schlüssel = nur Bestellnummer, d. h. ein Vertrag je Bestellung (beeinflusst K3) |
| BUDGET_EUR | **Muss** | EKPO-NETWR (Bestellwert) | Manuelle Pflege im Tool; Feldhoheit wechselt auf Excel |
| LIEFERANT_ID / -NAME | Soll | EKKO-LIFNR / LFA1-NAME1 | Manuelle Auswahl im Vertragsassistenten |
| BEZEICHNUNG | Soll | EKPO-TXZ01 (Kurztext) | Bezeichnung = Bestellnummer, manuell überschreibbar |
| KONTIERUNG (PSP) | **Soll, sehr wichtig** | EKKN-PS_PSP_PNR | Hauptregel R2 der CATS-Zuordnung braucht das PSP-Element. Ohne Feld: PSP-Element im Vertragsassistenten manuell pflegen (einmalig je Vertrag) |
| START / ENDE | Soll | EKKO-KDATB/KDATE oder Lieferdatum/Leistungszeitraum | Manuelle Pflege (Laufzeit ist für Forecast und Ampel Pflicht) |
| MENGE + MENGENEINHEIT | Kann | EKPO-MENGE / MEINS | `BUDGET_PT = BUDGET_EUR / Tagessatz` |
| TAGESSATZ | Kann | EKPO-NETPR / PEINH | Manuelle Pflege in den Konditionen |
| BEREITS BERECHNET / NOCH ZU BERECHNEN | Kann | Bestellentwicklung | Kein Rechnungsabgleich (betrifft erst V2) |
| SAP_KONTRAKT | Kann | EKPO-KONNR | Bündelung zu Vertragsgruppen manuell (K3) |
| LOESCHKZ | Kann | EKPO-LOEKZ | Stornierte Bestellungen müssen manuell auf Status `STORNIERT` gesetzt werden |

Faustregel: Liefert ZDP90 **Bestellnummer, Bestellwert, PSP-Element und Laufzeit**, ist der Import
voll tragfähig. Alles Weitere ist Komfort.

**11.2a Schlüssel je nach Exportebene**

| ZDP90 liefert … | Vertragsschlüssel im Tool |
|---|---|
| eine Zeile je Bestellposition | `(SAP_EBELN, SAP_EBELP)` – wie geplant |
| eine Zeile je Bestellung | `(SAP_EBELN, "")` – ein Vertrag je Bestellung |
| mehrere Zeilen je Position (z. B. je Kontierung oder je Lieferung) | Import **verdichtet** vor dem Abgleich auf Position (Werte summiert, Kontierung = Zeile mit höchstem Wert); die Strukturanalyse weist darauf hin |

Mengeneinheit `H`/`STD` → `BUDGET_PT = MENGE / STD_JE_PT`, `ABRECH_EINHEIT = STUNDE`.

### 11.3 Ablauf im Detail

1. **Lesen** (XLSX bevorzugt; CSV unterstützt).
2. **Mapping** über `tbl_ImportMapping` (Typ `VERTRAG`).
3. **Validierung je Zeile:**
   - Fehler: EBELN leer; Ende < Start; Budget EUR nicht numerisch.
   - Warnung: Lieferant unbekannt (wird angelegt); Kontierung keinem Projekt zuordenbar;
     Menge × Preis ≠ Wert (> 1 %); Löschkennzeichen gesetzt.
4. **Abgleich** über Schlüssel `(SAP_EBELN, SAP_EBELP)` gegen `tbl_Vertrag`:

| Fall | Aktion |
|---|---|
| Neu in SAP, nicht im Tool | Vertrag anlegen mit `STATUS = ENTWURF`, Projekt über Kontierungsmapping vorbelegt; erscheint in Liste „Anzureichernde Verträge“ |
| Vorhanden, SAP-Felder geändert | **Nur Felder mit Quelle `S` aktualisieren**; jede Änderung → `tbl_Vertragsaenderung` (`QUELLE = IMPORT`) + `tbl_Aenderung` |
| Vorhanden, unverändert | Nichts (nur `IMPORT_ID` bleibt) |
| Im Tool, aber nicht im Export | **Nicht löschen.** Kennzeichnen als Hinweis „nicht in letztem Export“ – Export kann gefiltert gewesen sein |
| Löschkennzeichen in SAP | Status-Vorschlag `STORNIERT`, Bestätigung durch Anwender in Vorschau |
| Konditionsänderung (neuer NETPR) | Neue Konditionszeile ab Importdatum? **Nein** – Vorschlag in Vorschau, Gültig-ab muss Anwender bestätigen | 

*Begründung „nie automatisch löschen“:* Ein gefilterter Export (z. B. nur ein Einkäufergruppe) würde
sonst Verträge vernichten. Löschen ist immer eine bewusste Entscheidung.

*Begründung Konditionen nicht automatisch:* Der Gültigkeitsbeginn eines neuen Preises steht nicht
zuverlässig in der Bestellung; ein falsches Datum verfälscht alle EUR-Werte rückwirkend.

5. **Strukturanalyse** (wegen K3): Anzahl Bestellungen mit mehreren Positionen, Anteil Positionen
   mit Kontraktbezug, Positionen je Kontrakt, Positionen mit mehreren PSP-Elementen. Daraus ein
   Vorschlag für Vertragsgruppen (`BESTELLUNG` oder `KONTRAKT`), den der Anwender übernehmen oder
   verwerfen kann.
6. **Vorschau** (Zähler + Diff-Liste) → **Bestätigung** → **Commit** → `tbl_Import` (Status, Zähler)
   → optional Neuberechnung.

### 11.4 Optional: Mitarbeiterimport (V1.1)
Interne MA aus SAP HR-Export (PERNR, Name, OE, Kostenstelle, Ein-/Austritt), Abgleich über PERNR,
gleiche Feldhoheitslogik. Externe werden im Tool gepflegt.

### 11.5 Import „Fremdleistungsmanagement Zuordnungen“ (FLM)

Verfügbare SAP-Auswertung, eine Zeile je **Person × Bestellposition**. Die Spalten laut Screenshot:
Personalnummer, Einkaufsbeleg/Position, Name, Lieferant (GeschPartner), Kurztext, Bestellnettopreis,
Bestellmenge/BME, Gültigkeiten, OrgEinheit, Kostenstelle, **PSP-Element**, Leistungsart sowie
Sperr- und Löschkennzeichen der Person.

**Bedeutung:** Diese Auswertung liefert die **Verbindung Person ↔ Bestellposition ↔ PSP-Element**
direkt aus SAP. Damit gilt:
- Die Vertragszuordnung (`tbl_Zuordnung`) muss nicht mehr von Hand gepflegt werden. Sie wird importiert;
  ihre Felder wechseln von Feldhoheit `E` auf `S`.
- Externe Mitarbeiter (Personalnummer, Name, Lieferant, OE, Kostenstelle) werden angelegt bzw. aktualisiert.
- Die Hauptregel R2 der CATS-Zuordnung (Person + PSP-Element + Datum) bekommt ihre Daten vollständig aus SAP.
- Bestellpositionen, die es noch nicht gibt, werden als Vertragsgerüst angelegt
  (Kurztext, Lieferant, Laufzeit, PSP-Element, Preis, Menge).

**Ein Import, fünf Zieltabellen** (Importtyp `ZUORDNUNG`):

| Ziel | Schlüssel | Verarbeitung |
|---|---|---|
| `tbl_Lieferant` | GeschPartner (ohne führende Nullen) | Neu anlegen; bestehende: Name aktualisieren |
| `tbl_Mitarbeiter` | Personalnummer (ohne führende Nullen) | Neu anlegen als `EXTERN`, `CATS_RELEVANT = WAHR`; bestehende: Name, OE, Kostenstelle, Lieferant aktualisieren. Lösch- bzw. Sperrkennzeichen → `INAKTIV` mit Hinweis in der Vorschau; bestehende Mitarbeiter werden **nicht** reaktiviert |
| `tbl_Vertrag` | Einkaufsbeleg + Position | Je Position **einmal** (Zeilen mehrerer Personen werden verdichtet, Menge siehe Budgetableitung). Neue Positionen als `EXTERN_DL`/`ENTWURF`, Projekt über die Kontierungsmuster; bestehende: Bezeichnung, Lieferant, Kontierung, Laufzeit, Einheit und Budget aktualisieren, Budget-/Laufzeitänderungen mit Grund „Import …“ in `tbl_Vertragsaenderung` |
| `tbl_Kondition` | Vertrag | Tagessatz nur für neue Verträge bzw. Verträge ohne Tagessatz; weicht der Preis vom aktuell gültigen Tagessatz ab, nur Hinweis (Satzwechsel pflegt der Mensch im Vertragsassistenten) |
| `tbl_Zuordnung` | Personalnummer + Einkaufsbeleg + Position + Gültig ab | Abgleich neu/geändert/unverändert (Gültig bis, Kontingent). Zuordnungen, die im Export fehlen, werden **noch nicht** markiert: Solange unklar ist, ob ein Export gefiltert ist, wäre der Hinweis irreführend (nach Test mit echten Daten entscheiden) |

**Umsetzungsregeln (Phase 4):**
- Analyse und Schreiben sind getrennt: Die Vorschau zeigt alle Neu-/Änderungsaktionen mit „alt → neu“,
  geschrieben wird erst mit „Importieren“. Fehlerhafte Zeilen (Pflichtfeld leer, Wert unlesbar) werden
  übersprungen und in `tbl_ImportFehler` protokolliert; über der Fehlerquote `IMPORT_FEHLERQUOTE_MAX`
  fragt der Assistent nach.
- **Leere Zellen überschreiben keine vorhandenen Werte.** *Begründung:* Exporte mit ausgeblendeten oder
  leeren Spalten dürfen gepflegte Daten nicht löschen.
- Gespeicherte Schlüssel (Personalnummer, Lieferantennummer, Bestellnummer) bleiben in der gespeicherten
  Schreibweise; „00012345“ aus der Datei findet „12345“ im Bestand.
- Derselbe Import ein zweites Mal ändert nichts (Idempotenz, VBA-Test gegen die Python-Referenz).
- Das Schreiben ist **nicht transaktional**: Bricht es mit einem Laufzeitfehler ab, können einzelne Tabellen
  schon geschrieben sein, und vergebene IDs bleiben als Lücke im Nummernkreis. Da der Import idempotent ist,
  wird die Datei nach Behebung der Ursache einfach erneut importiert; es entsteht nichts doppelt.
  *Begründung:* Alle Tabellen werden im Speicher vorbereitet und erst am Ende in einem Zug geschrieben,
  das Zeitfenster ist klein; eine echte Rücksicherung würde eine Kopie aller Tabellen erfordern.

**Budgetableitung** (BME = STD, geklärt):
- `ABRECH_EINHEIT = STUNDE`
- `TAGESSATZ = Bestellnettopreis × 8` (Original als `STUNDENSATZ`)
- Personenkontingent: `KONTINGENT_PT = Bestellmenge / 8`
- Positionsbudget:
  - `BUDGET_PT` = Summe der Personenmengen / 8, solange `FLM_MENGE_JE_PERSON = WAHR`
    (Aussage Fachbereich: „vermutlich je Person“). Sonst die Positionsmenge / 8 ohne Summierung.
  - `BUDGET_EUR = BUDGET_PT × 8 × Bestellnettopreis`.
- **Prüfhilfe in der Vorschau:** Haben alle Personen einer Position exakt dieselbe Bestellmenge,
  wird das gemeldet. Das ist ein Indiz, dass die Menge doch je Position gilt.
- **Empfohlene Gegenprobe:** eine Position mit zwei Personen heraussuchen und die Bestellmenge mit
  der Bestellung in SAP vergleichen.

**Datensparsamkeit:** Adresse, Liegenschaft, Telefon, E-Mail, Titel, Paten, BS-Kennung sowie
Angelegt-/Geändert-Informationen werden **nicht** übernommen. Der Import liest nur die gemappten
Spalten. Empfehlung: In SAP eine **Layoutvariante** speichern, die nur die benötigten Spalten enthält.
Dann verlassen die übrigen Daten SAP gar nicht erst; das erleichtert die Abstimmung mit BR und DSB.

**Offene Fragen zur Auswertung:**

| # | Frage | Warum |
|---|---|---|
| F1 | Welche Personalnummer steht in CATS? | ✅ „Personalnr“ |
| F2 | „GültBeginn/GültigEnde“ = Laufzeit der Position, „Gültig ab/bis“ = Einsatz der Person? | ✅ vermutlich ja – mit Beispieldaten prüfen |
| F3 | Einheit der BME? | ✅ STD (Stunde); Bestellnettopreis = Stundensatz |
| F4 | Bestellmenge je Person oder je Position? | ✅ jede Bestellposition gehört genau einer Person (Fachbereich, 03.12.2026) – Menge der Position = Menge der Person; mehrere Personen auf einer Position erzeugen einen Hinweis |
| F5 | Transaktionsname der FLM-Auswertung? | ✅ `ZFLM_PERSON` |

**Abgleich mit den echten Exporten (01.12.2026).** Die ersten Mappings beruhten auf gekürzten Spaltennamen aus einem
Screenshot („Personalnr“, „GeschPartner“, „BME“, „GültBeginn“ …); der echte FLM-Export hat die langen Namen
(„Personalnummer“, „Geschäftspartner“, „Bestellmengeneinheit“, „Beginn GültZeitraum“, „Ende GültigkZeitr.“,
„Organisationseinheit“, „Per.Sperrkenn.“, „Per.Löschkenn.“, „Personalnummer HR“). Beide Schreibweisen stehen jetzt
als Alternativen im Mapping. Die Kopfzeilen der echten Exporte liegen ohne Daten in
`tests/data/kopf_flm_export.txt` bzw. `kopf_cats_export.txt`; `tools/check_export_headers.py` (Teil von `check_all`)
prüft, dass alle Pflicht- und erwarteten Felder erkannt werden.

**Löschkz-Zuordnung** (Werte `true`/`false`): Zeilen mit `true` sind in SAP gelöschte Personenzuordnungen. Sie werden
nicht importiert und erscheinen als Hinweis; eine bereits vorhandene Zuordnung bleibt bestehen und wird vom
Anwender im Vertrag beendet (Feldname `ZU_GELOESCHT`, erkannt werden true/wahr/x/ja/1).
**Personalart** (im Beispiel `1`) und **Endlieferung** (im Beispiel leer) werden vorerst nicht ausgewertet.

**Härtung für Echtdaten (Produktionsreife, 01.12.2026).** Sperr-/Löschkennzeichen der Person zählen nur, wenn sie
wahr sind (`true`/`wahr`/`X`/`ja`/`1`; `false` = aktiv). Doppelte Zeilen (Person, Position, Gültig ab) werden einmal
verarbeitet (Hinweis), sonst würde die Menge doppelt ins Budget eingehen. Eine Position ohne jede Bestellmenge
setzt kein Budget (bestehende Werte bleiben). Ende ab Jahr 2100 (SAP `31.12.9999`) gilt als unbefristet: das
Vertragsende bleibt leer und wird im Vertrag gepflegt (Hinweis). Ende vor Beginn und eine Währung ungleich EUR
erzeugen Hinweise. Für beide Importe gilt: ein unlesbarer Wert in einem **optionalen** Feld verwirft die Zeile nicht
mehr (Hinweis, Feld leer); `00.00.0000` gilt als leer; Datumswerte mit Uhrzeit werden auf den Tag gekürzt.
CATS: „PSP-Element“ ist kein Pflichtfeld mehr (Buchungen mit Bestellbezug ordnet R1 zu, sonst Klärung); Hinweis,
wenn die Datei den gewählten Zeitraum am Anfang oder Ende um mehr als 7 Tage nicht abdeckt (Teil-/Wochenexport –
der Periodenersatz würde sonst Buchungen ohne Ersatz löschen). Schlägt das Schreiben eines Imports fehl, muss die
Datei neu geprüft werden (kein zweiter Klick auf denselben Plan).

### 11.5a Automatische Freigabe importierter Verträge (Phase 8c)

Neue Verträge aus dem FLM-Import kommen als ENTWURF. Damit im Normalbetrieb nur noch importiert werden muss,
prüft `modFreigabe` nach jedem FLM-Import und nach dem Speichern eines Projekts oder Vertrags alle importierten Entwürfe:

| Schritt | Regel |
|---|---|
| Projekt | leer → aus den Kontierungsmustern (`tbl_Kontierung`), nur aktive Projekte |
| Vertragsverantwortlicher | leer → Verantwortlicher des Projekts |
| Status | AKTIV, wenn die Pflichtangaben für AKTIV vorliegen: Projekt, Verantwortlicher, Beginn ≤ Ende, Budget PT und EUR, Lieferant (extern), mindestens ein Tagessatz; ABGELAUFEN statt AKTIV, wenn das Ende vor heute liegt |
| Ausnahmen | von Hand angelegte Verträge (ohne `IMPORT_ID`), inaktive Verträge und Verträge, deren Status jemand in der Maske geändert hat (`tbl_Aenderung`, Feld STATUS, Quelle FORM) – dort entscheidet der Mensch |

Offene Entwürfe stehen mit Grund in `L_Freigabe` („Offene Freigaben“, Startseite): keine Kontierung bzw. kein
passendes Muster, Projekt ohne Verantwortlichen, Laufzeit fehlt, kein Tagessatz, Status von Hand gesetzt.
Änderungen protokolliert `tbl_Aenderung` mit Quelle SYSTEM. Ein Fehler in der Freigabe bricht den Import nicht ab (Hinweis in der Importmeldung; „Offene Freigaben“ wiederholt sie). Abschaltbar über `FLM_AUTO_FREIGABE`.
*Begründung:* Die Pflichtfelder für AKTIV (Kap. 9) lassen sich fast immer aus SAP-Daten und den einmal gepflegten
Kontierungsmustern ableiten; manuelle Freigabe je Vertrag wäre der größte laufende Aufwand gewesen.

### 11.6 Abrechnungsbelege (SD / ZDP90) – Einordnung

Der Export `SD_<Belegnr>_<Datum>` enthält Stunden je Person, Tag und PSP-Element mit **Stundensatz
und Nettowert** sowie fakturierte, zurückgestellte und abgesagte Stunden.

**Wichtige Unterscheidung:** Ist das die aufwandsbezogene Fakturierung (11.1), dann sind Stundensatz
und Nettowert **Verkaufspreise**: Was in Rechnung gestellt wird, nicht was der Lieferant laut Bestellung
kostet. Die Vertragsüberwachung (Budget der Bestellung beim Lieferanten) rechnet deshalb mit dem
**Bestellnettopreis** aus der FLM-Auswertung, nicht mit dem SD-Stundensatz.

Nutzen der SD-Belege (Roadmap, nach Klärung K11):
- Abgleich der Stunden CATS ↔ Abrechnung (fehlende oder abgesagte Stunden),
- Erlös- bzw. Deckungsbeitragssicht je Vertrag (Verkauf − Einkauf),
- Frühwarnung bei zurückgestellten oder abgesagten Stunden.

**K11 geklärt (03.12.2026):** Das Tool überwacht nur das Einkaufsbudget beim Lieferanten; Quellen sind FLM
(`ZFLM_PERSON`) und CATS. Ein SD-/ZDP90-Import wird nicht gebaut (bleibt Roadmap).

---

## 12. Importprozess SAP-CATS

### 12.1 Quelle in SAP

| Option | Transaktion | Bewertung |
|---|---|---|
| **A (empfohlen)** | **CATS_DA** (Arbeitszeiten anzeigen) bzw. **CADO** mit Layoutvariante; Export Excel | Einzelbuchungen mit PERNR, Datum, Stunden, Empfänger, Status |
| B | SE16N auf **CATSDB** | Enthält COUNTER (eindeutiger Schlüssel), STATUS, RAUFNR, RPROJ, EBELN/EBELP, STOKZ |
| C | Kostenstellen-/Projektberichte (CJI3, KSB1) | Nur bewertete Kosten, keine Stunden je Tag – ungeeignet |

**Mindestfelder:** PERNR, Datum, Stunden, Empfängerobjekt (PSP/Auftrag/KST).
**Empfohlen zusätzlich:** Bestellnummer/-position (Externe), Status, Zähler, Leistungsart.

**Sichtung des vorhandenen CATS-Exports (`EXPORT_20261201_…`, nur Kopfzeile):**

| Spalte im Export | Zielfeld | Bewertung |
|---|---|---|
| Name des Mitarbeiters bzw. Bewerbers | `MA_NAME` (nur Anzeige) | Kein Schlüssel: Namen sind nicht eindeutig |
| *(fehlt)* | `PERNR` | **Spalte „Personalnummer“ im Layout ergänzen** – Pflicht für die Zuordnung |
| Datum | `DATUM` | ✔ |
| Anzahl (Maßeinheit) + Interne Maßeinheit | `STUNDEN` + `EINHEIT` | ✔ Umrechnung, falls Einheit ≠ Stunde |
| Kontierung (Empf.) | `KONTIERUNG` | ✔ Format (PSP extern/intern) mit Daten prüfen |
| Leistungsart | `LEISTUNGSART` | ✔ |
| **Einkaufsbeleg, Position** | `SAP_EBELN`, `SAP_EBELP` | ✔ **Bestellbezug vorhanden** → Regel R1 wird Hauptregel, wo gefüllt |
| Status-/Prozessierungskennzeichen | `CATS_STATUS` | ✔ Werte mit Daten prüfen (Filter `CATS_STATUS_FILTER`) |
| Kurztext | – | wird nicht übernommen |
| Wochentaginformation, Erstellt am, **Erfassungsuhrzeit**, Letzte Änderung | – | **bewusst nicht übernehmen.** Erfassungszeitpunkte erlauben Rückschlüsse auf Arbeitsverhalten und sind für die Vertragsüberwachung nicht nötig. Am besten aus dem Layout entfernen |

**Echter Export (01.12.2026):** Kopfzeile in Zeile 3, Spalten u. a. „Personalnummer“, „Nachname“, „Vorname“,
„Einkaufsbeleg“, „Position“, „Arbeitstag“, „PSP-Element“, „Stunden“, „Statustext“, „Status“. Es gibt **keine
Einheitenspalte** – die Menge ist immer in Stunden, dezimal (8,25 = 8 h 15 min). „Status“ `30` = genehmigt, passend zu `CATS_STATUS_FILTER` (Vorgabe `30`). Als Anzeigename dient „Nachname“.

### 12.2 Grundsatzentscheidung: Periodenersatz

**Entscheidung:** Ein CATS-Import deklariert einen **Zeitraum** (`von`–`bis`, monatsgenau empfohlen).
Alle vorhandenen Buchungen in `tbl_CATS` mit Datum in diesem Zeitraum werden **vollständig ersetzt**.

| Alternative | Problem |
|---|---|
| Anhängen | Doppelte Stunden bei Wiederholung; Korrekturen/Stornos in SAP werden nie nachvollzogen |
| Upsert über COUNTER | Nur möglich, wenn COUNTER exportiert wird (bei CATS_DA nicht immer); gelöschte Buchungen werden nicht erkannt |
| **Periodenersatz** ✔ | Idempotent (Doppelimport schadet nicht), Nachbuchungen werden durch erneuten Import der Vormonate übernommen, einfach erklärbar |

**Empfohlener Rhythmus:** Monatlich am ~5. Arbeitstag den **Vormonat und die zwei Monate davor**
importieren (rollierend 3 Monate). Damit werden Nachbuchungen und Korrekturen automatisch übernommen.

**Schutzmechanismen:**
- Datei enthält Buchungen **außerhalb** des Zeitraums → Warnung, diese werden ignoriert.
- Datei deckt den Zeitraum erkennbar nicht ab (z. B. ein Monat ohne Buchungen, obwohl Vormonate
  im Bestand ≥ X h hatten) → deutliche Warnung („Monat 2026-10: Bestand 3.420 h, Datei 0 h – falscher
  Export?“).
- Stundensumme alt vs. neu je Monat in der Vorschau.

### 12.3 Ablauf

1. **Datei + Zeitraum** (Vorschlag aus min/max Datum der Datei, auf Monatsgrenzen gerundet).
2. **Mapping** (`tbl_ImportMapping`, Typ `CATS`).
3. **Validierung:**
   - Fehler: Datum leer/ungültig; Stunden nicht numerisch; PERNR leer.
   - Filter: Status ≠ `CATS_STATUS_FILTER` → ausgeschlossen (gezählt, nicht Fehler).
   - Warnung: Stunden > 16 je Buchung; Datum in der Zukunft; PERNR unbekannt.
4. **Anreicherung:**
   - `MA_ID` über PERNR (normalisiert).
   - `PROJEKT_ID` über `tbl_Kontierung` (exakt vor Muster; Muster nach Priorität).
   - `JAHR`, `MONAT` aus Datum.
5. **Vertragszuordnung – Regelkaskade** (siehe 12.4).
6. **Vorschau:** Zeilen alt/neu je Monat, Stundensummen, Zuordnungsquote, Liste offener Stunden.
7. **Commit:** Zeilen im Zeitraum entfernen (im Array), neue anfügen, Tabelle in einem Vorgang schreiben,
   `tbl_Import` mit Zählern, `PERIODE_VON/BIS`.
8. **Neuberechnung** (Default an) – aktualisiert `DATENSTAND` auf Ende des letzten vollständig
   importierten Monats (oder manuell gewählten Stichtag).

### 12.4 Regelkaskade CATS-Buchung → Vertrag

Wird in Schritt 5 **und bei jeder Neuberechnung** ausgeführt (weil sich Zuordnungen/Overrides
nachträglich ändern können – Klärungen wirken so auch rückwirkend).

| Stufe | Regel | Zuordnung, wenn … |
|---|---|---|
| R0 | **Manuelle Regel** (`tbl_CATS_Override`) | PERNR (+ Kontierung) + Datum im Gültigkeitszeitraum passt → Vertrag oder `IGNORIEREN` |
| R1 | **Bestellbezug** | CATS-Zeile enthält EBELN/EBELP und es gibt genau einen Vertrag dazu – laut CATS-Export sind die Spalten vorhanden; stärkste Regel, wo gefüllt |
| R2 | **MA + PSP-Element + Datum** ★ | Genau eine aktive Zuordnung des MA am Datum auf einen Vertrag, dessen `KONTIERUNG` = PSP-Element der Buchung (exakt) – Hauptregel für Buchungen ohne Bestellbezug |
| R3 | **MA + Projekt + Datum** | Wie R2, aber PSP-Element nur auf Projektebene gleich (über `tbl_Kontierung`) – fängt Buchungen auf Unter-PSP-Elementen ab |
| R4 | **MA + Datum** | Genau eine aktive Zuordnung des MA am Datum (unabhängig vom Projekt) – *nur wenn Config `R4_AKTIV`* |
| R5 | **Mehrdeutig** | Mehrere Kandidaten → Priorisierung: (a) Vertrag mit Restbudget > 0, (b) früheres Enddatum zuerst („Altvertrag wird zuerst verbraucht“) – *nur wenn Config `R5_AUTO`*, sonst offen |
| – | **Offen** | Keine Regel greift → `VERTRAG_ID = OFFEN`, erscheint in `L_Klaerung` |

*Begründung der Reihenfolge:* Von der stärksten zur schwächsten Evidenz. R4/R5 sind konfigurierbar,
weil sie in manchen Organisationen falsch zuordnen würden (z. B. MA bucht auch Gemeinkostenstunden).
Jede Zeile speichert `ZUORD_REGEL` → nachvollziehbar, welche Regel gegriffen hat; Auswertung
„Anteil R5“ zeigt, wo Stammdaten gepflegt werden sollten.

### 12.5 Umrechnung und Verdichtung
- `PT = STUNDEN / Vertrag.StdJePTEff`; bei `OFFEN`: Default.
- Verdichtung nach `(VERTRAG_ID, MA_ID, PERIODE)` → `tbl_CATS_Monat`, inkl. EUR (Tagessatz am
  Buchungsdatum – bei Satzwechsel im Monat wird tagesgenau bewertet, deshalb erfolgt die Bewertung
  **vor** der Verdichtung auf Zeilenebene).
- **Aufbewahrung (umgesetzt, `modCatsArchiv`):** Einzelbuchungen älter als `AUFBEWAHRUNG_MONATE_EINZEL` Monate vor dem
  Datenstand werden auf Anforderung des Administrators entfernt (vorher Sicherung und „CATS neu zuordnen“). Der letzte
  verdichtete Monat steht in `CATS_ARCHIV_BIS`; seine und alle früheren Zeilen in `tbl_CATS_Monat` bleiben bei jeder
  späteren Neuzuordnung unverändert, der CATS-Import übernimmt keine Buchungen dieser Monate (Hinweis), offene
  Stunden dieser Monate erscheinen nicht mehr in der Klärungsliste. Kennzahlen und Forecast rechnen weiter auf
  `tbl_CATS_Monat` und ändern sich durch die Verdichtung nicht.

### 12.6 Rückgängig machen
- **MVP:** SharePoint-Versionsverlauf (jeder Commit speichert vorher → eine Version vor dem Import
  existiert immer) + Hinweis im Importdialog. Zusätzlich Option „Sicherungskopie lokal ablegen“
  (`SaveCopyAs` in `%TEMP%`/Dokumente).
- **V2:** Funktion „Import zurücksetzen“ für den **letzten** CATS-Import: ersetzte Zeilen werden vor dem
  Commit in ein Archivblatt `X_CATS_Undo` geschrieben und bei Rücksetzung wiederhergestellt.
- *Begründung:* Ein vollständiges Undo für beliebige Importe ist in Excel unverhältnismäßig teuer;
  „letzter Import“ deckt 95 % der realen Fälle ab.

### 12.6a Umsetzung Phase 5a – präzisierte Regeln

Spezifikation und Erwartungswerte: `tools/reference_cats.py` (Golden File `tests/golden/cats_zuordnung.csv`,
Testdaten `tools/testdata_cats.py`).

- **Zuordnung immer über den ganzen Bestand:** Beim Import wird der künftige Gesamtinhalt von `tbl_CATS`
  (Bestand außerhalb des Zeitraums + Datei) im Speicher gebildet und vollständig neu zugeordnet. Die Vorschau
  zeigt damit exakt, was geschrieben wird. *Begründung:* R5 hängt vom Verbrauch ab; eine Zuordnung nur der
  neuen Zeilen wäre von der Importreihenfolge abhängig und nicht idempotent.
- **Kandidaten** sind aktive Zuordnungen des Mitarbeiters am Buchungsdatum (leeres Ab/Bis = offen) auf
  Verträge, die nicht `STORNIERT` und nicht gelöscht sind. Verträge im Status `ENTWURF` zählen mit, weil
  importierte Verträge zunächst Entwürfe sind.
- **R0:** Bei mehreren passenden manuellen Regeln gewinnt die mit Kontierung vor der ohne, dann die mit dem
  späteren „Gültig ab“. Ziel `IGNORIEREN` nimmt die Buchung aus allen Auswertungen.
- **R1:** Bestellung + Position; ist die Position in CATS leer, genügt die Bestellung, wenn es genau einen
  Vertrag dazu gibt.
- **R2 → R3 → R4:** R3 wird nur geprüft, wenn R2 keinen Kandidaten hat, R4 nur, wenn R2 und R3 keinen
  haben. Mehrere Kandidaten auf einer Stufe → mehrdeutig (R5 oder offen).
- **R5:** Nach allen anderen Regeln, Buchungen nach Datum. Der Verbrauch je Vertrag beginnt mit den PT aller
  R0–R4-Buchungen (ganzer Bestand). Kandidaten nach Ende aufsteigend, dann Vertrags-ID; gewählt wird der
  erste mit Budget > 0 und Verbrauch < Budget, sonst der erste.
- **Offen** wird nach Grund unterschieden: `OFFEN_PERNR` (Personalnummer unbekannt), `OFFEN_MEHRDEUTIG`,
  `OFFEN` (keine Regel). Das erleichtert die Klärung (Phase 5b).
- **Bewertung:** PT = Stunden / `STD_JE_PT` des Vertrags (leer = Standard 8); EUR = PT × Tagessatz am
  Buchungstag (bei Überschneidung der mit dem späteren „Gültig ab“). Offene und ignorierte Buchungen
  bekommen PT mit Standard und keine EUR.
- **Verdichtung** `tbl_CATS_Monat` je Vertrag, MA, Monat und Projekt; offene Buchungen als `OFFEN` mit dem
  Projekt ihrer Kontierung, ignorierte entfallen. `ARBEITSTAGE` = Arbeitstage des Monats innerhalb der
  Vertragslaufzeit. Die Tabelle wird bei jedem Import und bei „CATS neu zuordnen“ vollständig neu geschrieben.
- **Statusfilter:** `CATS_STATUS_FILTER` (mehrere Werte mit Komma). Ist die Statusspalte vorhanden, werden
  Zeilen mit anderem oder leerem Status nicht übernommen (gezählt, kein Fehler).
- **Schutz:** Rückfrage, wenn vorhandene Buchungen ersetzt werden; Hinweis bei Monaten im Zeitraum, die in
  der Datei keine, im Bestand aber Stunden haben.
- **Zugeordnet** heißt: Die Buchung liegt auf einem gültigen Vertrag. Ignorierte Buchungen zählen weder als
  zugeordnet noch als offen; eine manuelle Regel auf einen stornierten oder unbekannten Vertrag gilt als offen.
  Vorschau, Importhistorie, „CATS neu zuordnen“ und `tbl_CATS_Monat` verwenden dieselbe Definition.
- **Schreiben:** Die Monatsverdichtung wird vor dem ersten Schreiben berechnet; danach werden `tbl_CATS` und
  `tbl_CATS_Monat` geschrieben. Bricht das Schreiben ab, meldet der Assistent das; Abhilfe ist ein erneuter
  Import derselben Datei (Periodenersatz) bzw. „CATS neu zuordnen“. Doppelte Personalnummern oder
  Vertrags-IDs in den Stammdaten: der erste Eintrag gilt.
- **„CATS neu zuordnen“** (Startseite) führt die Regelkaskade nach Pflege von Zuordnungen, Kontierungen,
  Mitarbeitern oder manuellen Regeln erneut für alle Buchungen aus.
- **Klärung (5b):** `L_Klaerung` verdichtet offene Buchungen je Personalnummer, Kontierung, Monat und Grund
  (Stunden absteigend) mit Vertragsvorschlägen: zuerst Verträge mit Zuordnung des Mitarbeiters im Zeitraum,
  dann Verträge im Projekt der Kontierung. Doppelklick öffnet `frmKlaerung`: Vertrag zuweisen oder ignorieren
  legt eine manuelle Regel (R0) an – Zeitraum vorbelegt mit dem Monat, „nur diese Kontierung“ vorbelegt,
  Begründung Pflicht. Regeln derselben Person und Kontierung dürfen sich zeitlich nicht überschneiden.
  Unbekannte Personalnummer → „Mitarbeiter anlegen“ (Maske vorbelegt mit Personalnummer und Name aus CATS).
  Nach jeder Aktion wird automatisch neu zugeordnet. Spezifikation: `klaerung()`/`vorschlag()` in
  `tools/reference_cats.py`.
- **Name aus CATS (`tbl_CATS.MA_NAME`)** wird nur für unbekannte Personalnummern gespeichert und bei der
  nächsten Zuordnung geleert, sobald der Mitarbeiter angelegt ist (Datensparsamkeit).
- **Sicherungskopie:** Vor jedem Import (FLM und CATS) legt der Assistent eine Kopie der Arbeitsmappe im
  Unterordner `Sicherung` ab (`SICHERUNG_VOR_IMPORT`, die letzten `SICHERUNG_ANZAHL` werden aufbewahrt).
  Bei einer Ablage im Web (SharePoint) entfällt die Kopie mit Hinweis; dort übernimmt der Versionsverlauf
  (Kap. 12.6). Rückgängig machen = Sicherung öffnen; „Import zurücksetzen“ bleibt V2.

*Typischer Konfliktfall bei Externen (K1):* Ein Externer hat einen Alt- und einen Anschlussvertrag auf
**demselben** PSP-Element mit überlappender Laufzeit. R2 findet dann zwei Kandidaten. Lösung:
Zuordnungszeiträume im Tool überlappungsfrei pflegen (Formular warnt) oder R5 aktivieren.

*Voraussetzung für R2:* Unbekannte Personalnummern im CATS-Export werden in der Importvorschau
aufgelistet, mit Button „Mitarbeiter anlegen“ (vorbelegt mit PERNR und – falls im Export – Name).

### 12.7 Externe ohne CATS (laut K1 nicht erforderlich, nur Rückfallebene)
Wenn Externe nicht in CATS buchen (Klärung K1): Option **„Leistungsnachweis-Import“** (V1.1) aus
Leistungserfassungsblättern (ML81N-Liste / ME2N-Bestellentwicklung) monatlich je Bestellung –
gleiche Tabelle `tbl_CATS` mit `PERNR` = Platzhalter je Vertrag und Quelle `LEB`. Alternativ manuelle
Monatserfassung im Formular. *Begründung:* Das Datenmodell bleibt gleich; nur die Quelle variiert.
