"""Synthetische FLM-Testdaten ("Fremdleistungsmanagement Zuordnungen").

Gemeinsame Quelle fuer tools/gen_testdata.py (schreibt tests/data/flm_sample.xlsx) und
tools/reference_import_flm.py (berechnet die erwarteten Importergebnisse).

Spaltenueberschriften wie im SAP-Screenshot vom 01.12.2026; zusaetzliche Spalten
(Telefon, E-Mail) muessen vom Import ignoriert werden. Abgedeckte Sonderfaelle:
  - Titelzeilen ueber der Kopfzeile (Kopfzeile in Excel-Zeile 3)
  - Bestellposition mit zwei Personen und gleicher Menge (Hinweis)
  - Person auf zwei Bestellpositionen
  - Personalnummer als Text mit fuehrenden Nullen bzw. als Zahl
  - fehlende Personenzuordnungs-Gueltigkeit (-> Vertragslaufzeit)
  - Loeschkennzeichen (-> Status INAKTIV + Hinweis)
  - fehlende Personalnummer, ungueltiges Datum (-> Fehler, Zeile wird uebersprungen)
  - Mengeneinheit TAG statt STD
  - Loeschkz-Zuordnung true (-> Zeile wird nicht importiert, Hinweis), false/leer (-> normal)
  - Sperrkennzeichen "false" (-> aktiv), doppelte Zeile (-> Hinweis, einmal gezaehlt),
    Position ohne Menge (-> Budget leer), Ende 31.12.9999 (-> offen, Hinweis), Waehrung CHF (-> Hinweis),
    ungueltiges optionales Datum "Gueltig bis" (-> Hinweis, Feld leer), 00.00.0000 (-> leer)
"""
import datetime as dt

TITLE_ROWS = [["Fremdleistungsmanagement Zuordnungen"], ["Stichtag 01.12.2026"]]

HEADERS = ["Personalnr", "Einkaufsbeleg", "Position", "Nachname", "Vorname", "Kurztext", "GeschPartner",
           "Name des Geschäftspartners", "Bestellnettopreis", "Währg", "Bestellmenge", "BME", "GültBeginn",
           "GültigEnde", "Gültig ab", "Gültig bis", "OrgEinheit", "PSP-Element", "Leistungsart", "Kostenstelle",
           "Per.Sperrk", "Per.Löschk", "PerNr HR", "Telefon Dienstleister", "E-Mail DL",
           "Löschkz-Zuordnung"]

D = dt.datetime

ROWS = [
    [90000001, 4500000001, 10, "Muster", "Max", "Entwicklung Backend", 100001, "Alpha IT GmbH", 120, "EUR", 800,
     "STD", D(2026, 1, 1), D(2026, 12, 31), D(2026, 1, 1), D(2026, 6, 30), "OE-1", "P-4711-01", "LA1", "KST1",
     None, None, 1001, "0221 1", "max@example.org", "false"],
    [90000002, 4500000001, 10, "Beispiel", "Erika", "Entwicklung Backend", 100001, "Alpha IT GmbH", 120, "EUR", 800,
     "STD", D(2026, 1, 1), D(2026, 12, 31), D(2026, 3, 1), D(2026, 12, 31), "OE-1", "P-4711-01", "LA1", "KST1",
     None, None, 1002, "0221 2", "erika@example.org"],
    [90000001, 4500000001, 20, "Muster", "Max", "Architekturberatung", 100001, "Alpha IT GmbH", 140, "EUR", 320,
     "STD", D(2026, 7, 1), D(2026, 12, 31), None, None, "OE-1", "P-4711-02", "LA1", "KST1",
     None, None, 1001, "0221 1", "max@example.org"],
    ["00012345", 4500000002, 10, "Test", "Tina", "Testmanagement", 100002, "Beta Consulting AG", 100, "EUR", 1200,
     "STD", D(2026, 2, 1), D(2027, 1, 31), D(2026, 2, 1), D(2027, 1, 31), "OE-2", "P-0815-01", "LA2", "KST2",
     None, "X", 1003, None, None],
    [None, 4500000003, 10, "Ohne", "Nummer", "Fehlerfall", 100002, "Beta Consulting AG", 100, "EUR", 100,
     "STD", D(2026, 1, 1), D(2026, 12, 31), None, None, "OE-2", "P-0815-02", "LA2", "KST2",
     None, None, None, None, None],
    [90000003, 4500000003, 10, "Datum", "Falsch", "Fehlerfall", 100002, "Beta Consulting AG", 100, "EUR", 100,
     "STD", "31.02.2026", D(2026, 12, 31), None, None, "OE-2", "P-0815-02", "LA2", "KST2",
     None, None, None, None, None],
    [90000004, 4500000004, 10, "Tage", "Tim", "Projektleitung", 100003, "Gamma GmbH", 950, "EUR", 50,
     "TAG", D(2026, 1, 1), D(2026, 12, 31), D(2026, 1, 1), D(2026, 12, 31), "OE-3", "P-9999-01", "LA3", "KST3",
     None, None, 1004, None, None, False],
    [90000006, 4500000005, 10, "Offen", "Olga", "Daueraufgabe", 100003, "Gamma GmbH", 100, "CHF", None,
     "STD", D(2026, 1, 1), D(9999, 12, 31), D(2026, 1, 1), "31.13.2026", "OE-3", "P-9999-02", "LA3", "KST3",
     "false", None, 1006, None, None, False],
    [90000006, 4500000005, 10, "Offen", "Olga", "Daueraufgabe", 100003, "Gamma GmbH", 100, "CHF", None,
     "STD", D(2026, 1, 1), D(9999, 12, 31), D(2026, 1, 1), "00.00.0000", "OE-3", "P-9999-02", "LA3", "KST3",
     "false", None, 1006, None, None, False],
    [90000005, 4500000004, 10, "Geloescht", "Gerd", "Projektleitung", 100003, "Gamma GmbH", 950, "EUR", 50,
     "TAG", D(2026, 1, 1), D(2026, 12, 31), D(2026, 1, 1), D(2026, 12, 31), "OE-3", "P-9999-01", "LA3", "KST3",
     None, None, 1005, None, None, True],
]

HEADER_EXCEL_ROW = len(TITLE_ROWS) + 1   # Kopfzeile in Excel-Zeile 3
