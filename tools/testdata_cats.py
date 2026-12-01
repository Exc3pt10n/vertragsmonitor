"""Synthetische CATS-Testdaten mit Stammdaten (Spezifikation der Regelkaskade, docs Kap. 12.4).

Gemeinsame Quelle fuer tools/gen_testdata.py (schreibt tests/data/cats_sample.xlsx und
tests/data/cats_<tabelle>.csv) und tools/reference_cats.py (erwartete Zuordnung, Bewertung, Verdichtung).

Importzeitraum 01.01.2026-31.03.2026. Abgedeckte Faelle (Excel-Zeile im Kommentar der ROWS):
  R0 manuelle Regel (IGNORIEREN und Zielvertrag), R1 Bestellbezug (mit und ohne Position),
  R2 MA+PSP, R3 MA+Projekt (Unter-PSP ueber Kontierungsmuster), R4 nur MA+Datum (konfigurierbar),
  R5 Mehrdeutigkeit (frueheres Ende zuerst, Restbudget, Reihenfolge nach Datum), OFFEN (keine Regel,
  unbekannte Personalnummer, inaktive Zuordnung, stornierter Vertrag), Satzwechsel im Monat,
  vertragsindividuelle Stunden je PT, Einheit TAG, Storno (negative Stunden), > 16 h,
  Statusfilter, Buchung ausserhalb des Zeitraums, Fehlerzeilen (Datum leer, Stunden unlesbar).
"""
import datetime as dt

D = dt.date

PERIODE_VON = D(2026, 1, 1)
PERIODE_BIS = D(2026, 3, 31)
STICHTAG = D(2026, 12, 1)
STATUS_FILTER = "30"
STD_JE_PT = 8.0
LAND = "NW"

TITLE_ROWS = [["Arbeitszeitblatt: Anzeige der Daten"]]
HEADER_EXCEL_ROW = 2

HEADERS = ["Personalnummer", "Name des Mitarbeiters bzw. Bewerbers", "Datum", "Anzahl (Maßeinheit)",
           "Interne Maßeinheit", "Kontierung (Empf.)", "Einkaufsbeleg", "Position", "Leistungsart",
           "Status-/Prozessierungskennzeichen", "Erfassungsuhrzeit", "Kurztext"]


def _r(pernr, name, datum, menge, einheit, kont, ebeln="", ebelp="", status="30"):
    return [pernr, name, datum, menge, einheit, kont, ebeln, ebelp, "L100", status, "08:15:00", "Text"]


ROWS = [
    _r("00001001", "Muster, Max", D(2026, 1, 5), 8, "STD", "P-100-01"),          # 3  R2 V1, Satz 800
    _r("00001001", "Muster, Max", D(2026, 2, 16), 8, "STD", "P-100-01"),         # 4  R2 V1, Satz 880
    _r("00001001", "Muster, Max", D(2026, 2, 13), 4, "STD", "P-100-01"),         # 5  R2 V1, Satz 800
    _r("00001001", "Muster, Max", D(2026, 1, 6), 8, "STD", "P-100-02"),          # 6  R2 V2, 7,5 h je PT
    _r("00001001", "Muster, Max", D(2026, 1, 7), 6, "STD", "P-100-99"),          # 7  R3 mehrdeutig V1/V2
    _r("00001001", "Muster, Max", D(2026, 1, 8), 1, "TAG", "P-100-01"),          # 8  Einheit TAG
    _r("00001001", "Muster, Max", D(2026, 1, 9), "4-", "STD", "P-100-01"),       # 9  Storno
    _r("00001001", "Muster, Max", D(2026, 1, 12), 17, "STD", "P-100-01"),        # 10 > 16 h
    _r("00001001", "Muster, Max", D(2026, 1, 13), 8, "STD", "P-100-01", status="20"),  # 11 Statusfilter
    _r("1002", "Beispiel, Erika", D(2026, 1, 21), 8, "STD", "P-200-01"),         # 12 R2 mehrdeutig V3/V4
    _r("1002", "Beispiel, Erika", D(2026, 1, 19), 8, "STD", "P-200-01"),         # 13
    _r("1002", "Beispiel, Erika", D(2026, 1, 20), 8, "STD", "P-200-01"),         # 14
    _r(1003, "Test, Tina", D(2026, 1, 14), 8, "STD", "KST-4711"),                # 15 nur R4
    _r(1003, "Test, Tina", D(2026, 2, 10), 2, "STD", "INT-ADMIN"),               # 16 R0 IGNORIEREN
    _r(1003, "Test, Tina", D(2026, 3, 2), 8, "STD", "P-200-01"),                 # 17 R0 Zielvertrag
    _r("1004", "Extern, Ernst", D(2026, 1, 15), 8, "STD", "P-100-01", "4500000001", "10"),  # 18 R1
    _r("1004", "Extern, Ernst", D(2026, 1, 16), 8, "STD", "P-500-01", "4500000009", "10"),  # 19 OFFEN
    _r("9999", "Unbekannt, Udo", D(2026, 1, 15), 8, "STD", "P-100-01"),          # 20 PERNR unbekannt
    _r("1005", "Inaktiv, Ida", D(2026, 1, 15), 8, "STD", "P-100-01"),            # 21 Zuordnung inaktiv
    _r("00001001", "Muster, Max", D(2026, 4, 1), 8, "STD", "P-100-01"),          # 22 ausserhalb
    _r("00001001", "Muster, Max", None, 8, "STD", "P-100-01"),                   # 23 Fehler Datum
    _r("00001001", "Muster, Max", D(2026, 1, 20), "abc", "STD", "P-100-01"),     # 24 Fehler Stunden
    _r(1003, "Test, Tina", D(2026, 2, 3), 8, "STD", "P-300-01"),                 # 25 V5 storniert -> R4
    _r("1004", "Extern, Ernst", D(2026, 1, 22), 8, "STD", "P-100-01", "4500000001"),        # 26 R1 ohne Pos.
]

# Stammdaten, Spaltennamen wie in schema/columns.csv
MITARBEITER = [
    {"MA_ID": "MA000001", "PERNR": "1001", "NACHNAME": "Muster", "VORNAME": "Max"},
    {"MA_ID": "MA000002", "PERNR": "1002", "NACHNAME": "Beispiel", "VORNAME": "Erika"},
    {"MA_ID": "MA000003", "PERNR": "1003", "NACHNAME": "Test", "VORNAME": "Tina"},
    {"MA_ID": "MA000004", "PERNR": "00001004", "NACHNAME": "Extern", "VORNAME": "Ernst"},
    {"MA_ID": "MA000005", "PERNR": "1005", "NACHNAME": "Inaktiv", "VORNAME": "Ida"},
]

VERTRAG = [
    {"VERTRAG_ID": "V000001", "SAP_EBELN": "4500000001", "SAP_EBELP": "10", "KONTIERUNG": "P-100-01",
     "PROJEKT_ID": "PRJ1", "STATUS": "AKTIV", "START": D(2026, 1, 1), "ENDE": D(2026, 12, 31),
     "STD_JE_PT": None, "BUDGET_PT": 100.0},
    {"VERTRAG_ID": "V000002", "SAP_EBELN": "4500000002", "SAP_EBELP": "10", "KONTIERUNG": "P-100-02",
     "PROJEKT_ID": "PRJ1", "STATUS": "ENTWURF", "START": D(2026, 1, 1), "ENDE": D(2026, 6, 30),
     "STD_JE_PT": 7.5, "BUDGET_PT": 50.0},
    {"VERTRAG_ID": "V000003", "SAP_EBELN": "", "SAP_EBELP": "", "KONTIERUNG": "P-200-01",
     "PROJEKT_ID": "PRJ2", "STATUS": "AKTIV", "START": D(2026, 1, 1), "ENDE": D(2026, 3, 31),
     "STD_JE_PT": None, "BUDGET_PT": 2.0},
    {"VERTRAG_ID": "V000004", "SAP_EBELN": "", "SAP_EBELP": "", "KONTIERUNG": "P-200-01",
     "PROJEKT_ID": "PRJ2", "STATUS": "AKTIV", "START": D(2026, 1, 1), "ENDE": D(2026, 12, 31),
     "STD_JE_PT": None, "BUDGET_PT": 100.0},
    {"VERTRAG_ID": "V000005", "SAP_EBELN": "", "SAP_EBELP": "", "KONTIERUNG": "P-300-01",
     "PROJEKT_ID": "PRJ3", "STATUS": "STORNIERT", "START": D(2026, 1, 1), "ENDE": D(2026, 12, 31),
     "STD_JE_PT": None, "BUDGET_PT": 10.0},
]

ZUORDNUNG = [
    {"ZUORDNUNG_ID": "Z000001", "MA_ID": "MA000001", "VERTRAG_ID": "V000001", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 12, 31), "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000002", "MA_ID": "MA000001", "VERTRAG_ID": "V000002", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 6, 30), "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000003", "MA_ID": "MA000002", "VERTRAG_ID": "V000003", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 3, 31), "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000004", "MA_ID": "MA000002", "VERTRAG_ID": "V000004", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": None, "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000005", "MA_ID": "MA000003", "VERTRAG_ID": "V000004", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 12, 31), "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000006", "MA_ID": "MA000003", "VERTRAG_ID": "V000005", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 12, 31), "AKTIV": True},
    {"ZUORDNUNG_ID": "Z000007", "MA_ID": "MA000005", "VERTRAG_ID": "V000001", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 12, 31), "AKTIV": False},
]

KONDITION = [
    {"KONDITION_ID": "K000001", "VERTRAG_ID": "V000001", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 2, 14), "TAGESSATZ": 800.0},
    {"KONDITION_ID": "K000002", "VERTRAG_ID": "V000001", "GUELTIG_AB": D(2026, 2, 15),
     "GUELTIG_BIS": D(2026, 12, 31), "TAGESSATZ": 880.0},
    {"KONDITION_ID": "K000003", "VERTRAG_ID": "V000002", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 6, 30), "TAGESSATZ": 900.0},
    {"KONDITION_ID": "K000004", "VERTRAG_ID": "V000003", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 3, 31), "TAGESSATZ": 1000.0},
    {"KONDITION_ID": "K000005", "VERTRAG_ID": "V000004", "GUELTIG_AB": D(2026, 1, 1),
     "GUELTIG_BIS": D(2026, 12, 31), "TAGESSATZ": 1100.0},
]

KONTIERUNG = [
    {"KONTIERUNG": "P-100*", "KONT_TYP": "PSP", "PROJEKT_ID": "PRJ1", "PRIORITAET": 100},
    {"KONTIERUNG": "P-200-01", "KONT_TYP": "PSP", "PROJEKT_ID": "PRJ2", "PRIORITAET": 100},
]

OVERRIDE = [
    {"OVERRIDE_ID": "CO000001", "PERNR": "1003", "KONTIERUNG": "INT-ADMIN", "GUELTIG_AB": D(2026, 2, 1),
     "GUELTIG_BIS": D(2026, 2, 28), "VERTRAG_ID": "IGNORIEREN", "BEGRUENDUNG": "Gemeinkosten"},
    {"OVERRIDE_ID": "CO000002", "PERNR": "1003", "KONTIERUNG": "", "GUELTIG_AB": D(2026, 3, 1),
     "GUELTIG_BIS": D(2026, 3, 31), "VERTRAG_ID": "V000004", "BEGRUENDUNG": "Klaerung Maerz"},
]

STAMM = {
    "mitarbeiter": MITARBEITER,
    "vertrag": VERTRAG,
    "zuordnung": ZUORDNUNG,
    "kondition": KONDITION,
    "kontierung": KONTIERUNG,
    "override": OVERRIDE,
}

# Handtest (build/ANLEITUNG.md): passt zu den Daten aus dem FLM-Handtest (tests/data/flm_sample.xlsx)
HANDTEST_ROWS = [
    _r(90000001, "Muster, Max", D(2026, 1, 5), 8, "STD", "P-4711-01"),            # R2
    _r(90000001, "Muster, Max", D(2026, 1, 6), 6, "STD", "P-4711-01"),            # R2
    _r(90000002, "Beispiel, Erika", D(2026, 3, 2), 8, "STD", "P-4711-01"),        # R2
    _r(90000002, "Beispiel, Erika", D(2026, 1, 15), 8, "STD", "P-4711-01"),       # vor Zuordnungsbeginn -> offen
    _r("00012345", "Test, Tina", D(2026, 2, 3), 8, "STD", "P-0815-01", "4500000002", "10"),  # R1
    _r(90000004, "Tage, Tim", D(2026, 1, 7), 8, "STD", "P-9999-01"),              # R2
    _r(77777777, "Neu, Nina", D(2026, 1, 8), 8, "STD", "P-4711-01"),              # PERNR unbekannt
    _r(90000001, "Muster, Max", D(2026, 1, 13), 4, "STD", "P-4711-01", status="20"),  # Statusfilter
    _r(90000001, "Muster, Max", D(2026, 2, 20), 8, "STD", "KST1"),                # offen, mit R4 -> Vertrag
]
