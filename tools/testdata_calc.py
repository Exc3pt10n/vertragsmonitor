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
  -- Forecast (6b) --
  C16 Satzwechsel im Forecastzeitraum (Tagessatz ab 01.11.2026 hoeher)
  C17 einziger Mitarbeiter tritt am 30.11.2026 aus (effektives Ende vor Vertragsende)
  C18 Override RATE, C19 Override END_PT, C20 Override ENDE_EINSATZ, C21 abgelaufener Override
  C22 Budget reicht nicht bis Vertragsende (Reichweite), C23 Budget bei D schon ueberschritten
  Ohne Tagessatz: C13 (Forecast-EUR leer). Snapshots fuer C01 (Budgettrend 1 und 3 Monate).
  -- Ampel (7a) --
  C01 Verlaengerungsbedarf JA und Entscheidungstermin vorbei (ENTSCHEIDUNG rot, Exposure + Monatskosten),
  offene Stunden von M1 (DATENQUALITAET), C05 EXTERN_ANUE mit Vorgaenger C03 und Bedarf NEIN,
  C08 Buchungen nach Vertragsende (NACH_ENDE), C22 Forecast ueber MAX_PT, C03 beendet (neutral),
  C15 Entwurf ohne Laufzeit, C24 Forecast 107 % des Budgets (sonst gelb), aber ueber MAX_PT -> rot. Schwellen aus schema/seeds/schwellwerte.csv. Variante AMPEL_INTERN_AUS:
  Datenschutzschalter INTERN_PERSONENBEZUG = FALSCH (keine MA-Ampel fuer Interne).
  -- Jahresziele (PT je Kalenderjahr) --
  C01 einjaehrig (Ziel = Budget), C02 beginnt im November, C04/C05/C12/C17 laufen ins Jahr 2027,
  Ziel fuer 2027 bei C01 liegt ausserhalb der Laufzeit (wird ignoriert).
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
FC_GEWICHTE = (0.5, 0.3, 0.2)     # 3M, 6M, gesamt
FC_MIN_MONATE_IST = 3


def _v(vid, start, ende, budget_pt, budget_eur, projekt="PRJ1", status="AKTIV", kuend=None, vorlauf=None,
       lieferant="L1", art="EXTERN_DL", aktiv=True, verl=None, max_pt=None, max_eur=None, vorgaenger=None,
       verantw=None):
    return {"VERTRAG_ID": vid, "BEZEICHNUNG": "Szenario " + vid, "PROJEKT_ID": projekt, "LIEFERANT_ID": lieferant,
            "VERTRAGSART": art, "STATUS": status, "START": start, "ENDE": ende, "BUDGET_PT": budget_pt,
            "BUDGET_EUR": budget_eur, "KUEND_FRIST_TAGE": kuend, "BESCHAFF_VORLAUF_TAGE": vorlauf, "AKTIV": aktiv,
            "VERL_BEDARF": verl, "MAX_PT": max_pt, "MAX_EUR": max_eur, "VORGAENGER_ID": vorgaenger,
            "VERTRAGSVERANTW": verantw}


VERTRAG = [
    _v("C01", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0, kuend=90, verl="JA"),
    _v("C02", D(2026, 11, 1), D(2027, 4, 30), 100.0, 95000.0, projekt="PRJ2"),
    _v("C03", D(2026, 1, 1), D(2026, 6, 30), 80.0, 76000.0, projekt="PRJ2", status="ABGELAUFEN", vorlauf=20),
    _v("C04", D(2026, 8, 1), D(2027, 1, 31), 60.0, 57000.0),
    _v("C05", D(2026, 5, 1), D(2027, 4, 30), 120.0, 114000.0, verl="NEIN", art="EXTERN_ANUE", vorgaenger="C03",
       verantw="Herr Zwei"),
    _v("C06", D(2026, 1, 1), D(2026, 12, 31), None, None, projekt="PRJ2"),
    _v("C07", D(2026, 3, 16), D(2026, 12, 15), 90.0, 85500.0),
    _v("C08", D(2026, 2, 1), D(2026, 8, 31), 70.0, 66500.0, projekt="PRJ2"),
    _v("C09", D(2026, 1, 1), D(2026, 12, 31), 150.0, 142500.0, lieferant="L2"),
    _v("C10", D(2026, 1, 1), D(2026, 12, 31), 150.0, 142500.0, lieferant="L2"),
    _v("C11", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0, projekt="PRJ2"),
    _v("C12", D(2026, 9, 10), D(2027, 12, 31), 300.0, 285000.0),
    _v("C13", D(2026, 1, 1), D(2026, 12, 31), 100.0, 95000.0),
    _v("C14", D(2026, 1, 1), D(2026, 12, 31), 100.0, 95000.0, status="STORNIERT"),
    _v("C15", None, None, 50.0, 47500.0, status="ENTWURF"),
    _v("C16", D(2026, 1, 1), D(2026, 12, 31), 200.0, 200000.0),
    _v("C17", D(2026, 1, 1), D(2027, 3, 31), 250.0, 237500.0),
    _v("C18", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0),
    _v("C19", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0),
    _v("C20", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0),
    _v("C21", D(2026, 1, 1), D(2026, 12, 31), 200.0, 190000.0),
    _v("C22", D(2026, 1, 1), D(2026, 12, 31), 140.0, 133000.0, max_pt=150.0, lieferant="L2", verantw="Frau Drei"),
    _v("C23", D(2026, 1, 1), D(2026, 12, 31), 80.0, 76000.0),
    _v("C24", D(2026, 1, 1), D(2026, 12, 31), 112.0, 106400.0, projekt="PRJ2", max_pt=115.0),
]

MITARBEITER = [
    {"MA_ID": "M1", "NACHNAME": "Muster", "VORNAME": "Max", "MA_ART": "EXTERN", "CATS_RELEVANT": True},
    {"MA_ID": "M2", "NACHNAME": "Beispiel", "VORNAME": "Erika", "MA_ART": "EXTERN"},
    {"MA_ID": "M3", "NACHNAME": "Intern", "VORNAME": "Ina", "MA_ART": "INTERN", "CATS_RELEVANT": True},
    {"MA_ID": "M4", "NACHNAME": "Teil", "VORNAME": "Tom", "MA_ART": "EXTERN"},
    {"MA_ID": "M5", "NACHNAME": "Geht", "VORNAME": "Gina", "MA_ART": "EXTERN", "AUSTRITT": D(2026, 11, 30)},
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
    {"VERTRAG_ID": "C17", "MA_ID": "M5", "GUELTIG_AB": D(2026, 1, 1), "GUELTIG_BIS": None,
     "AUSLASTUNG_PCT": None, "AKTIV": True},
    {"VERTRAG_ID": "C04", "MA_ID": "M1", "GUELTIG_AB": D(2026, 8, 1), "GUELTIG_BIS": D(2027, 1, 31),
     "AUSLASTUNG_PCT": 0.6, "AKTIV": True},
]

PROJEKT = [
    {"PROJEKT_ID": "PRJ1", "PROJEKTNAME": "Projekt Eins", "VERANTWORTLICHER": "Frau Eins", "BUDGET_EUR": 1000000.0},
    {"PROJEKT_ID": "PRJ2", "PROJEKTNAME": "Projekt Zwei", "VERANTWORTLICHER": "Herr Zwei", "BUDGET_EUR": None},
]


def _monat(vid, ma, werte, satz=950.0):
    """werte: {Periode: PT}; EUR = PT x Satz"""
    return [{"VERTRAG_ID": vid, "MA_ID": ma, "PERIODE": p, "PT": pt, "EUR": pt * satz if satz else None,
             "STUNDEN": pt * 8.0} for p, pt in werte.items()]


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
    _monat("C16", "M2", {p: 10 for p in range(202601, 202610)}) +
    _monat("C17", "M5", {p: 12 for p in range(202601, 202610)}) +
    _monat("C18", "M4", {p: 10 for p in range(202601, 202610)}) +
    _monat("C19", "M4", {p: 10 for p in range(202601, 202610)}) +
    _monat("C20", "M4", {p: 10 for p in range(202601, 202610)}) +
    _monat("C21", "M4", {p: 10 for p in range(202601, 202610)}) +
    _monat("C22", "M2", {p: 14 for p in range(202601, 202610)}) +
    _monat("C23", "M2", {p: 10 for p in range(202601, 202610)}) +
    _monat("C24", "M2", {p: 10 for p in range(202601, 202610)}) +
    _monat("OFFEN", "M1", {202609: 2}, satz=None) +
    _monat("C01", "M1", {202610: 5})    # nach dem Datenstand: zaehlt nicht
)

def _k(vid, ab, bis, satz):
    return {"VERTRAG_ID": vid, "GUELTIG_AB": ab, "GUELTIG_BIS": bis, "TAGESSATZ": satz}


# Tagessaetze (EUR je PT); C13 bewusst ohne
KONDITION = ([_k(v, D(2026, 1, 1), D(2026, 12, 31), 950.0) for v in
              ("C01", "C06", "C08", "C09", "C10", "C11", "C18", "C19", "C20", "C21", "C22", "C23", "C24")] +
             [_k("C02", D(2026, 11, 1), D(2027, 4, 30), 950.0), _k("C03", D(2026, 1, 1), D(2026, 6, 30), 950.0),
              _k("C04", D(2026, 8, 1), D(2027, 1, 31), 950.0), _k("C05", D(2026, 5, 1), D(2027, 4, 30), 950.0),
              _k("C07", D(2026, 3, 16), D(2026, 12, 15), 950.0), _k("C12", D(2026, 9, 10), D(2027, 12, 31), 950.0),
              _k("C16", D(2026, 1, 1), D(2026, 10, 31), 1000.0), _k("C16", D(2026, 11, 1), D(2026, 12, 31), 1100.0),
              _k("C17", D(2026, 1, 1), D(2027, 3, 31), 950.0)])

FC_OVERRIDE = [
    {"OVERRIDE_ID": "FO1", "VERTRAG_ID": "C18", "ART": "RATE", "WERT": 0.25, "GUELTIG_BIS": D(2026, 12, 31)},
    {"OVERRIDE_ID": "FO2", "VERTRAG_ID": "C19", "ART": "END_PT", "WERT": 150.0, "GUELTIG_BIS": D(2026, 12, 31)},
    {"OVERRIDE_ID": "FO3", "VERTRAG_ID": "C20", "ART": "ENDE_EINSATZ", "WERT": D(2026, 10, 31),
     "GUELTIG_BIS": D(2026, 12, 31)},
    {"OVERRIDE_ID": "FO4", "VERTRAG_ID": "C21", "ART": "RATE", "WERT": 0.9, "GUELTIG_BIS": D(2026, 8, 31)},
]

SNAPSHOT = [
    {"DATENSTAND": D(2026, 6, 30), "VERTRAG_ID": "C01", "FC_EUR_ENDE": 160000.0},
    {"DATENSTAND": D(2026, 7, 31), "VERTRAG_ID": "C01", "FC_EUR_ENDE": 165000.0},
    {"DATENSTAND": D(2026, 8, 31), "VERTRAG_ID": "C01", "FC_EUR_ENDE": 170000.0},
    {"DATENSTAND": D(2026, 9, 30), "VERTRAG_ID": "C01", "FC_EUR_ENDE": 999999.0},   # gleicher Datenstand: ignoriert
    {"DATENSTAND": D(2026, 8, 31), "VERTRAG_ID": "C22", "FC_EUR_ENDE": 0.0},        # Basis 0: Prozent leer
]

def _j(vid, jahr, ziel, ma=None):
    return {"VERTRAG_ID": vid, "MA_ID": ma, "JAHR": jahr, "ZIEL_PT": ziel}


JAHRESZIEL = [
    # Ziel je Vertrag und Person (Kap. 13.12b); ohne Person = Altbestand, zaehlt nur in der Vertragssumme
    _j("C01", 2026, 60.0, "M1"), _j("C01", 2026, 30.0, "M2"),     # zwei Personen auf einem Vertrag (wie Interne)
    _j("C01", 2027, 10.0),                                         # ausserhalb der Laufzeit
    _j("C02", 2026, 15.0), _j("C02", 2027, 85.0),
    _j("C04", 2026, 30.0, "M1"), _j("C04", 2027, 30.0, "M1"),      # M1 auf zwei Vertraegen
    _j("C05", 2026, 60.0), _j("C05", 2027, 60.0),
    _j("C11", 2026, 20.0, "M3"),                                   # interne Person
    _j("C12", 2026, 20.0), _j("C12", 2027, 280.0),
    _j("C17", 2026, 60.0, "M5"), _j("C17", 2027, 50.0, "M5"),      # Austritt 30.11.2026
    _j("C17", 2025, 40.0, "M5"),                                   # anderes Jahr
]

# Jahresziele je Mitarbeiter (taeglich, Phase 9c): CATS-Einzelbuchungen bis zum Stichtag (letzter importierter Tag)
MA_STICHTAG = D(2026, 10, 14)


def _wochen(ma, erster, letzter, pt, vid="C01"):
    rows, d = [], erster
    while d <= letzter:
        rows.append({"MA_ID": ma, "DATUM": d, "PT": pt, "VERTRAG_ID": vid})
        d += dt.timedelta(days=7)
    return rows


CATS_EINZEL = (
    _wochen("M1", D(2026, 1, 5), D(2026, 7, 27), 1.0) +                      # extern auf C01 ...
    _wochen("M1", D(2026, 8, 3), D(2026, 10, 12), 1.0, vid="C04") +          # ... ab August auf C04
    _wochen("M3", D(2026, 1, 7), D(2026, 10, 14), 0.5, vid="C11") +          # intern auf C11
    [{"MA_ID": "M3", "DATUM": D(2026, 2, 10), "PT": 1.0, "VERTRAG_ID": "OFFEN"},       # offen: Hinweis
     {"MA_ID": "M3", "DATUM": D(2025, 12, 29), "PT": 3.0, "VERTRAG_ID": "C11"},       # Vorjahr: zaehlt nicht
     {"MA_ID": "M3", "DATUM": D(2026, 10, 20), "PT": 3.0, "VERTRAG_ID": "C11"},       # nach dem Stichtag
     {"MA_ID": "M1", "DATUM": D(2026, 3, 3), "PT": 2.0, "VERTRAG_ID": "IGNORIEREN"}] +  # ignoriert
    _wochen("M5", D(2026, 1, 6), D(2026, 10, 13), 1.5, vid="C17") +
    _wochen("M2", D(2026, 4, 1), D(2026, 10, 14), 0.8)                      # ab April (Zuordnung C01 ab 01.04.)
)

STAMM = {
    "vertrag": VERTRAG,
    "mitarbeiter": MITARBEITER,
    "zuordnung": ZUORDNUNG,
    "projekt": PROJEKT,
    "monat": CATS_MONAT,
    "kondition": KONDITION,
    "fcoverride": FC_OVERRIDE,
    "snapshot": SNAPSHOT,
    "jahresziel": JAHRESZIEL,
    "cats_einzel": CATS_EINZEL,
}

# Datenstand-Ermittlung: (manuell, Ende des letzten CATS-Importzeitraums, heute) -> erwartet
DATENSTAND_FAELLE = [
    (None, D(2026, 9, 30), D(2026, 12, 1), D(2026, 9, 30)),
    (None, D(2026, 11, 30), D(2026, 11, 15), D(2026, 10, 31)),   # Import reicht ueber den Vormonat hinaus
    (None, D(2026, 9, 15), D(2026, 12, 1), D(2026, 8, 31)),      # Zeitraum endet in der Monatsmitte
    (None, None, D(2026, 12, 1), D(2026, 11, 30)),               # ohne CATS-Import
    (D(2026, 6, 10), D(2026, 9, 30), D(2026, 12, 1), D(2026, 6, 30)),  # manuell -> Monatsende
]
