"""Synthetische Szenarien fuer die Berechnung (docs Kap. 13/15), Datenstand 30.09.2026.

Gemeinsame Quelle fuer tools/gen_testdata.py (schreibt tests/data/calc_<tabelle>.csv) und
tools/reference_calc.py (erwartete Kennzahlen). Ist-Werte kommen wie im Tool aus tbl_CATS_Monat.

Szenarien (VERTRAG_ID):
  C01 Normalfall, Laufzeit Kalenderjahr, gleichmaessige Leistung, zwei Mitarbeiter
  C02 noch nicht begonnen (Start nach D)
  C03 beendet (Ende vor D), REST_KT negativ
  C04 Start vor 2 Monaten (n < 3: alle Raten = Gesamtrate)
  C05 Start vor 5 Monaten (3 <= n < 6: Rate 6M = Gesamtrate)
  C06 ohne Budget (Quoten leer)
  C07 Start in der Monatsmitte (anteilige Arbeitstage im ersten Monat)
  C08 Buchungen nach Vertragsende (zaehlen im Ist, nicht in der Rate)
  C09 steigender Verbrauch (Trend STEIGEND)
  C10 fallender Verbrauch (Trend FALLEND)
  C11 Auslastung gepflegt (SOLL_PT aus Auslastung x Arbeitstagen)
  C12 Zeitfortschritt < 10 % (Burn-Index leer)
  C13 keine Buchungen trotz Laufzeit (Raten 0)
  C14 storniert (wird nicht berechnet)
  C15 ohne Start/Ende (Zeitkennzahlen leer)
Variante SAISON: Saisonfaktoren aktiv (Juli 0,85, August 0,7, Dezember 0,6).
"""
import datetime as dt

D = dt.date
DATENSTAND = D(2026, 9, 30)
LAND = "NW"
STD_JE_PT = 8.0
BESCHAFF_VORLAUF_TAGE = 42
BURN_MIN_ZEIT_PCT = 0.1
TREND_SCHWELLE = 0.05
SAISON = {7: 0.85, 8: 0.7, 12: 0.6}


def _v(vid, start, ende, budget_pt, budget_eur, projekt="PRJ1", status="AKTIV", kuend=None, vorlauf=None,
       lieferant="L1", art="EXTERN_DL", aktiv=True):
    return {"VERTRAG_ID": vid, "BEZEICHNUNG": "Szenario " + vid, "PROJEKT_ID": projekt, "LIEFERANT_ID": lieferant,
            "VERTRAGSART": art, "STATUS": status, "START": start, "ENDE": ende, "BUDGET_PT": budget_pt,
            "BUDGET_EUR": budget_eur, "KUEND_FRIST_TAGE": kuend, "BESCHAFF_VORLAUF_TAGE": vorlauf, "AKTIV": aktiv}


VERTRAG = [
    _v("C01", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0, kuend=90),
    _v("C02", D(2026, 11, 1), D(2027, 4, 30), 100.0, 95000.0, projekt="PRJ2"),
    _v("C03", D(2026, 1, 1), D(2026, 6, 30), 80.0, 76000.0, projekt="PRJ2", status="ABGELAUFEN", vorlauf=20),
    _v("C04", D(2026, 8, 1), D(2027, 1, 31), 60.0, 57000.0),
    _v("C05", D(2026, 5, 1), D(2027, 4, 30), 120.0, 114000.0),
    _v("C06", D(2026, 1, 1), D(2026, 12, 31), None, None, projekt="PRJ2"),
    _v("C07", D(2026, 3, 16), D(2026, 12, 15), 90.0, 85500.0),
    _v("C08", D(2026, 2, 1), D(2026, 8, 31), 70.0, 66500.0, projekt="PRJ2"),
    _v("C09", D(2026, 1, 1), D(2026, 12, 31), 150.0, 142500.0),
    _v("C10", D(2026, 1, 1), D(2026, 12, 31), 150.0, 142500.0),
    _v("C11", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0, projekt="PRJ2"),
    _v("C12", D(2026, 9, 10), D(2027, 12, 31), 300.0, 285000.0),
    _v("C13", D(2026, 1, 1), D(2026, 12, 31), 100.0, 95000.0),
    _v("C14", D(2026, 1, 1), D(2026, 12, 31), 100.0, 95000.0, status="STORNIERT"),
    _v("C15", None, None, 50.0, 47500.0, status="ENTWURF"),
]

MITARBEITER = [
    {"MA_ID": "M1", "NACHNAME": "Muster", "VORNAME": "Max", "MA_ART": "EXTERN"},
    {"MA_ID": "M2", "NACHNAME": "Beispiel", "VORNAME": "Erika", "MA_ART": "EXTERN"},
    {"MA_ID": "M3", "NACHNAME": "Intern", "VORNAME": "Ina", "MA_ART": "INTERN"},
    {"MA_ID": "M4", "NACHNAME": "Teil", "VORNAME": "Tom", "MA_ART": "EXTERN"},
]

ZUORDNUNG = [
    {"VERTRAG_ID": "C01", "MA_ID": "M1", "GUELTIG_AB": D(2026, 1, 1), "GUELTIG_BIS": D(2026, 12, 31),
     "AUSLASTUNG_PCT": None, "AKTIV": True},
    {"VERTRAG_ID": "C01", "MA_ID": "M2", "GUELTIG_AB": D(2026, 4, 1), "GUELTIG_BIS": D(2026, 12, 31),
     "AUSLASTUNG_PCT": None, "AKTIV": True},
    {"VERTRAG_ID": "C11", "MA_ID": "M3", "GUELTIG_AB": D(2026, 1, 1), "GUELTIG_BIS": D(2026, 12, 31),
     "AUSLASTUNG_PCT": 0.5, "AKTIV": True},
    {"VERTRAG_ID": "C11", "MA_ID": "M4", "GUELTIG_AB": D(2026, 7, 1), "GUELTIG_BIS": None,
     "AUSLASTUNG_PCT": 0.2, "AKTIV": True},
    {"VERTRAG_ID": "C03", "MA_ID": "M2", "GUELTIG_AB": D(2026, 1, 1), "GUELTIG_BIS": D(2026, 6, 30),
     "AUSLASTUNG_PCT": None, "AKTIV": True},
    {"VERTRAG_ID": "C09", "MA_ID": "M1", "GUELTIG_AB": D(2026, 1, 1), "GUELTIG_BIS": D(2026, 12, 31),
     "AUSLASTUNG_PCT": 0.3, "AKTIV": False},
]

PROJEKT = [
    {"PROJEKT_ID": "PRJ1", "PROJEKTNAME": "Projekt Eins", "VERANTWORTLICHER": "Frau Eins", "BUDGET_EUR": 1000000.0},
    {"PROJEKT_ID": "PRJ2", "PROJEKTNAME": "Projekt Zwei", "VERANTWORTLICHER": "Herr Zwei", "BUDGET_EUR": None},
]


def _monat(vid, ma, werte, satz=950.0):
    """werte: {Periode: PT}; EUR = PT x Satz"""
    return [{"VERTRAG_ID": vid, "MA_ID": ma, "PERIODE": p, "PT": pt, "EUR": pt * satz if satz else None}
            for p, pt in werte.items()]


CATS_MONAT = (
    _monat("C01", "M1", {202601: 10, 202602: 12, 202603: 14, 202604: 11, 202605: 9, 202606: 12, 202607: 8,
                         202608: 6, 202609: 13}) +
    _monat("C01", "M2", {202604: 5, 202605: 6, 202606: 6, 202607: 4, 202608: 3, 202609: 7}, satz=1000.0) +
    _monat("C03", "M2", {202601: 15, 202602: 14, 202603: 16, 202604: 12, 202605: 13, 202606: 10}) +
    _monat("C04", "M1", {202608: 9, 202609: 11}) +
    _monat("C05", "M4", {202605: 8, 202606: 9, 202607: 7, 202608: 6, 202609: 10}) +
    _monat("C06", "M3", {202603: 5, 202604: 5}, satz=None) +
    _monat("C07", "M1", {202603: 4, 202604: 10, 202605: 9, 202606: 10, 202607: 9, 202608: 7, 202609: 10}) +
    _monat("C08", "M2", {202602: 10, 202603: 10, 202604: 9, 202605: 11, 202606: 10, 202607: 8, 202608: 9,
                         202609: 3}) +
    _monat("C09", "M1", {202604: 4, 202605: 6, 202606: 8, 202607: 10, 202608: 12, 202609: 14}) +
    _monat("C10", "M4", {202601: 16, 202602: 15, 202603: 14, 202604: 12, 202605: 10, 202606: 8, 202607: 6,
                         202608: 4, 202609: 2}) +
    _monat("C11", "M3", {202601: 10, 202602: 10, 202603: 11, 202604: 10, 202605: 9, 202606: 10, 202607: 8,
                         202608: 7, 202609: 10}) +
    _monat("C11", "M4", {202607: 3, 202608: 4, 202609: 4}) +
    _monat("C12", "M2", {202609: 3}) +
    _monat("C14", "M1", {202605: 5}) +
    _monat("OFFEN", "M1", {202609: 2}, satz=None) +
    _monat("C01", "M1", {202610: 5})    # nach dem Datenstand: zaehlt nicht
)

STAMM = {
    "vertrag": VERTRAG,
    "mitarbeiter": MITARBEITER,
    "zuordnung": ZUORDNUNG,
    "projekt": PROJEKT,
    "monat": CATS_MONAT,
}

# Datenstand-Ermittlung: (manuell, Ende des letzten CATS-Importzeitraums, heute) -> erwartet
DATENSTAND_FAELLE = [
    (None, D(2026, 9, 30), D(2026, 12, 1), D(2026, 9, 30)),
    (None, D(2026, 11, 30), D(2026, 11, 15), D(2026, 10, 31)),   # Import reicht ueber den Vormonat hinaus
    (None, D(2026, 9, 15), D(2026, 12, 1), D(2026, 8, 31)),      # Zeitraum endet in der Monatsmitte
    (None, None, D(2026, 12, 1), D(2026, 11, 30)),               # ohne CATS-Import
    (D(2026, 6, 10), D(2026, 9, 30), D(2026, 12, 1), D(2026, 6, 30)),  # manuell -> Monatsende
]
