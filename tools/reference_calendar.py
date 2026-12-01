"""Referenzimplementierung des Arbeitstagskalenders (Spezifikation fuer modCalendar).

Erzeugt Golden Files, gegen die die VBA-Tests (modTest_Calendar) pruefen:
  tests/golden/kalender_feiertage.csv    LAND;DATUM;CODE;FAKTOR
  tests/golden/kalender_arbeitstage.csv  LAND;VON;BIS;ARBEITSTAGE

Aufruf:
  python3 tools/reference_calendar.py          -> Golden Files schreiben
  python3 tools/reference_calendar.py --check  -> pruefen, ob die Dateien aktuell sind

Regeln (docs Kap. 15.2):
  - Arbeitstage sind Mo-Fr; ein Feiertag reduziert den Tag um seinen Faktor
    (1 = ganzer Tag frei, 0.5 = halber Tag). Bei mehreren Eintraegen zaehlt der groesste Faktor.
  - Heiligabend (24.12.) und Silvester (31.12.) gelten als halbe Tage (Faktor 0.5, konfigurierbar).
  - Gesetzliche Feiertage nach Bundesland, Stand 2026 (Sonderfeiertage einzelner Jahre sind
    nicht enthalten und koennen in tbl_Feiertag von Hand ergaenzt werden).
"""
import datetime as dt
import os
import random
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden")

FAKTOR_24_12 = 0.5
FAKTOR_31_12 = 0.5

ALLE = None  # Kennzeichen fuer bundesweit


def easter(y):
    a = y % 19
    b = y // 100
    c = y % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = (h + l - 7 * m + 114) % 31 + 1
    return dt.date(y, month, day)


def holidays(year, land):
    """Liste (datum, code, faktor, bundesweit) fuer ein Jahr und Bundesland."""
    e = easter(year)
    rules = [
        (dt.date(year, 1, 1), "FT_NEUJAHR", 1.0, ALLE),
        (dt.date(year, 1, 6), "FT_DREIKOENIG", 1.0, {"BW", "BY", "ST"}),
        (dt.date(year, 3, 8), "FT_FRAUENTAG", 1.0,
         ({"BE"} if year >= 2019 else set()) | ({"MV"} if year >= 2023 else set())),
        (e - dt.timedelta(days=2), "FT_KARFREITAG", 1.0, ALLE),
        (e + dt.timedelta(days=1), "FT_OSTERMONTAG", 1.0, ALLE),
        (dt.date(year, 5, 1), "FT_TAG_DER_ARBEIT", 1.0, ALLE),
        (e + dt.timedelta(days=39), "FT_HIMMELFAHRT", 1.0, ALLE),
        (e + dt.timedelta(days=50), "FT_PFINGSTMONTAG", 1.0, ALLE),
        (e + dt.timedelta(days=60), "FT_FRONLEICHNAM", 1.0, {"BW", "BY", "HE", "NW", "RP", "SL"}),
        (dt.date(year, 8, 15), "FT_MARIAE_HIMMELFAHRT", 1.0, {"SL"}),
        (dt.date(year, 9, 20), "FT_WELTKINDERTAG", 1.0, {"TH"} if year >= 2019 else set()),
        (dt.date(year, 10, 3), "FT_DEUTSCHE_EINHEIT", 1.0, ALLE),
        (dt.date(year, 10, 31), "FT_REFORMATIONSTAG", 1.0,
         {"BB", "MV", "SN", "ST", "TH"} | ({"HB", "HH", "NI", "SH"} if year >= 2018 else set())),
        (dt.date(year, 11, 1), "FT_ALLERHEILIGEN", 1.0, {"BW", "BY", "NW", "RP", "SL"}),
        (buss_und_bettag(year), "FT_BUSS_UND_BETTAG", 1.0, {"SN"}),
        (dt.date(year, 12, 24), "FT_HEILIGABEND", FAKTOR_24_12, ALLE),
        (dt.date(year, 12, 25), "FT_WEIHNACHTEN_1", 1.0, ALLE),
        (dt.date(year, 12, 26), "FT_WEIHNACHTEN_2", 1.0, ALLE),
        (dt.date(year, 12, 31), "FT_SILVESTER", FAKTOR_31_12, ALLE),
    ]
    out = []
    for d, code, faktor, lands in rules:
        if faktor <= 0:
            continue
        if lands is ALLE:
            out.append((d, code, faktor, True))
        elif land in lands:
            out.append((d, code, faktor, False))
    return out


def buss_und_bettag(year):
    d = dt.date(year, 11, 22)
    while d.weekday() != 2:  # Mittwoch
        d -= dt.timedelta(days=1)
    return d


def day_factor_map(land, years):
    m = {}
    for y in years:
        for d, _, f, _ in holidays(y, land):
            m[d] = max(m.get(d, 0.0), f)
    return m


def workdays(von, bis, fmap):
    if von > bis:
        return 0.0
    total = 0.0
    d = von
    while d <= bis:
        if d.weekday() < 5:
            total += 1.0 - fmap.get(d, 0.0)
        d += dt.timedelta(days=1)
    return total


def fmt_num(x):
    s = ("%.4f" % x).rstrip("0").rstrip(".")
    return s if s else "0"


def build():
    files = {}
    lines = ["LAND;DATUM;CODE;FAKTOR"]
    for land in ("NW", "BY", "SN", "BE", "HH", "TH"):
        for y in range(2024, 2031):
            for d, code, f, _ in holidays(y, land):
                lines.append("%s;%s;%s;%s" % (land, d.isoformat(), code, fmt_num(f)))
    files["kalender_feiertage.csv"] = "\n".join(lines) + "\n"

    lines = ["LAND;VON;BIS;ARBEITSTAGE"]
    # Feiertage fuer alle Jahre, die ein Zeitraum beruehren kann (2024 + 2500 + 900 Tage < 2035)
    years = range(2023, 2036)
    for land in ("NW", "BY"):
        fmap = day_factor_map(land, years)
        for y in range(2024, 2031):
            for mth in range(1, 13):
                von = dt.date(y, mth, 1)
                bis = (dt.date(y + (mth == 12), mth % 12 + 1, 1) - dt.timedelta(days=1))
                lines.append("%s;%s;%s;%s" % (land, von.isoformat(), bis.isoformat(), fmt_num(workdays(von, bis, fmap))))
    # zufaellige, aber reproduzierbare Zeitraeume (auch ueber Jahresgrenzen, leere und umgekehrte)
    rnd = random.Random(4711)
    fmap = day_factor_map("NW", years)
    base = dt.date(2024, 1, 1)
    for _ in range(60):
        a = base + dt.timedelta(days=rnd.randint(0, 2500))
        b = a + dt.timedelta(days=rnd.randint(-5, 900))
        lines.append("NW;%s;%s;%s" % (a.isoformat(), b.isoformat(), fmt_num(workdays(a, b, fmap))))
    files["kalender_arbeitstage.csv"] = "\n".join(lines) + "\n"
    return files


def main():
    files = build()
    if "--check" in sys.argv:
        bad = 0
        for name, content in files.items():
            path = os.path.join(GOLDEN, name)
            if not os.path.exists(path) or open(path, encoding="utf-8", newline="").read() != content:
                print("FEHLER: tests/golden/%s ist nicht aktuell -> python3 tools/reference_calendar.py" % name)
                bad += 1
        if not bad:
            print("OK: Kalender-Golden-Files aktuell")
        return 1 if bad else 0
    os.makedirs(GOLDEN, exist_ok=True)
    for name, content in files.items():
        with open(os.path.join(GOLDEN, name), "w", encoding="utf-8", newline="") as f:
            f.write(content)
        print("geschrieben: tests/golden/%s (%d Zeilen)" % (name, content.count("\n")))
    return 0


if __name__ == "__main__":
    sys.exit(main())
