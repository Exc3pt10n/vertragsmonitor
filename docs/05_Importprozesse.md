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

### 11.1 Quelle in SAP: ZDP90

**Geklärt (K4):** ME2N steht nicht zur Verfügung. Vertragsdaten kommen aus der kundeneigenen
Transaktion **ZDP90**. Ihr Inhalt (Spalten, Ebene, Filter) ist noch nicht bekannt. Bis ein
Beispielexport vorliegt, gilt:

- Der Import ist **nicht an eine Transaktion gebunden**. Er arbeitet ausschließlich über das
  Spaltenmapping (`tbl_ImportMapping`), also über Spaltenüberschriften. Für ZDP90 muss nur das Mapping
  befüllt werden, nicht der Code geändert werden. Genau dafür war das Mapping vorgesehen (Kap. 3, V9).
- Welche Felder benötigt werden und was passiert, wenn ZDP90 sie nicht liefert, steht in 11.2.
- Die Ebene des Exports (eine Zeile je Bestellposition, je Bestellung oder je Kontrakt) ergibt sich
  aus dem Beispielexport und entscheidet zusammen mit K3 über den Schlüssel (11.2a).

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

**Ein Import, drei Zieltabellen** (Importtyp `ZUORDNUNG`):

| Ziel | Schlüssel | Verarbeitung |
|---|---|---|
| `tbl_Mitarbeiter` | Personalnummer | Neu anlegen als `EXTERN`, `CATS_RELEVANT = WAHR`; bestehende: Name, OE, Kostenstelle, Lieferant aktualisieren; Lösch- bzw. Sperrkennzeichen → Status-Vorschlag `AUSGESCHIEDEN`/`INAKTIV` (Bestätigung in der Vorschau) |
| `tbl_Vertrag` | Einkaufsbeleg + Position | Je Position **einmal** (Zeilen mehrerer Personen werden verdichtet, die Menge wird **nicht** summiert). Neue Positionen als `ENTWURF`; bestehende: nur SAP-Felder aktualisieren |
| `tbl_Zuordnung` | Personalnummer + Einkaufsbeleg + Position + Gültig ab | Abgleich wie beim Vertragsimport (neu/geändert/unverändert); Zuordnungen, die im Export fehlen, werden markiert, nicht gelöscht |

**Budgetableitung**, solange ZDP90 keinen Bestellwert liefert:
- `BUDGET_EUR = Bestellmenge × Bestellnettopreis`, Plausibilisierung in der Vorschau.
- `BUDGET_PT = Bestellmenge`, wenn die BME Tage bzw. PT sind. Sind es Stunden, `Bestellmenge / 8`.

**Datensparsamkeit:** Adresse, Liegenschaft, Telefon, E-Mail, Titel, Paten, BS-Kennung sowie
Angelegt-/Geändert-Informationen werden **nicht** übernommen. Der Import liest nur die gemappten
Spalten. Empfehlung: In SAP eine **Layoutvariante** speichern, die nur die benötigten Spalten enthält.
Dann verlassen die übrigen Daten SAP gar nicht erst; das erleichtert die Abstimmung mit BR und DSB.

**Offene Fragen zur Auswertung:**

| # | Frage | Warum |
|---|---|---|
| F1 | Welche Personalnummer steht in CATS: „Personalnr“ oder „PerNr HR“? | Schlüssel für die CATS-Zuordnung |
| F2 | Bedeuten „GültBeginn/GültigEnde“ die Laufzeit der Position und „Gültig ab/bis“ den Einsatz der Person? | Laufzeit vs. Zuordnungszeitraum |
| F3 | Welche Einheit hat die BME (Tag, Stunde, Leistungseinheit)? Bezieht sich der Bestellnettopreis auf 1 BME? | Budget PT/EUR |
| F4 | Steht die Bestellmenge in jeder Personenzeile für die ganze Position, oder ist sie je Person aufgeteilt? | Verdichtung ohne Doppelzählung |
| F5 | Ist das ZDP90 oder eine andere Transaktion? | Dokumentation der Quelle |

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
| R1 | **Bestellbezug** | CATS-Zeile enthält EBELN/EBELP und es gibt genau einen Vertrag dazu (laut K1 derzeit nicht im Export – Regel bleibt für den Fall, dass das Feld später kommt) |
| R2 | **MA + PSP-Element + Datum** ★ | Genau eine aktive Zuordnung des MA am Datum auf einen Vertrag, dessen `KONTIERUNG` = PSP-Element der Buchung (exakt) – **Hauptregel** |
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

### 12.6 Rückgängig machen
- **MVP:** SharePoint-Versionsverlauf (jeder Commit speichert vorher → eine Version vor dem Import
  existiert immer) + Hinweis im Importdialog. Zusätzlich Option „Sicherungskopie lokal ablegen“
  (`SaveCopyAs` in `%TEMP%`/Dokumente).
- **V2:** Funktion „Import zurücksetzen“ für den **letzten** CATS-Import: ersetzte Zeilen werden vor dem
  Commit in ein Archivblatt `X_CATS_Undo` geschrieben und bei Rücksetzung wiederhergestellt.
- *Begründung:* Ein vollständiges Undo für beliebige Importe ist in Excel unverhältnismäßig teuer;
  „letzter Import“ deckt 95 % der realen Fälle ab.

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
