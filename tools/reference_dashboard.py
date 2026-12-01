"""Referenz fuer das Management-Dashboard (Spezifikation fuer die Formeln von modDashboard, docs Kap. 16.3/16.9).

Eingaben: Szenarien aus tools/testdata_calc.py, Kennzahlen aus reference_calc, Ampeln aus reference_ampel (STANDARD),
Snapshots = testdata SNAPSHOT ohne Zeilen des Datenstands D + Snapshot der aktuellen Berechnung (wie WriteSnapshot).
Erzeugt tests/golden/dashboard.csv, Format ART;VARIANTE;SCHLUESSEL;FELD;WERT:
  KPI;<Var>;<Name>;;<Wert>
  TOP_RISIKO|TOP_DELTA|TOP_KOSTEN;<Var>;<Rang>;VERTRAG_ID;<id>   (COUNT_... = Anzahl Zeilen)
  CHART_ART;<Var>;<Vertragsart>;ROT|GELB|GRAU|GRUEN;<Anzahl>
  CHART_PROJ;<Var>;<Projekt>;BUDGET|FC;<EUR>
  VERLAUF;ALLE;<Datenstand>;FC|BUDGET;<EUR>

Filter (leer = alle): Vertragsart, Lieferant, Projekt-Verantwortlicher (ueber tbl_Projekt_Kennzahl). Maske M.
Regeln (leere Zahl = 0):
  AKTIV = |M und Status AKTIV|; ROT/GELB/GRAU = |M und Ampel|; MA_KRIT = |MA mit ANZ_KRITISCH > 0| (ohne Filter).
  B = M, Status AKTIV, BUDGET_EUR vorhanden. VERBRAUCH = Summe IST_EUR / Summe BUDGET_EUR ueber B,
  ZEIT = Summe(BUDGET_EUR x ZEIT_PCT) / Summe BUDGET_EUR, FC = Summe(FC_EUR_ENDE, sonst IST_EUR) / Summe BUDGET_EUR
  (leer, wenn Summe Budget 0); MEHRKOSTEN = Summe MEHRKOSTEN_EUR ueber M und Status AKTIV.
  Entscheidungen: M, Status AKTIV/ENTWURF, VERL_BEDARF <> NEIN, ENDE > D, Termin vorhanden; t = Termin - D:
  UEBERFAELLIG t < 0, E30 0..30, E60 31..60, E90 61..90 (wie L_Auslauf).
  Auslauf: M, Status AKTIV/ENTWURF, Start und Ende vorhanden; r = REST_KT: A30 0..30, A60 31..60, A90 61..90.
  Top 10 Risiken: M, Ampel ROT/GELB/GRAU nach RISIKO_SCORE absteigend, dann VERTRAG_ID.
  Top 5 Forecast-Veraenderung: M, FC_DELTA_EUR_1M vorhanden, nach |Delta| absteigend, dann VERTRAG_ID.
  Top 5 Kosten: M, FC_EUR_ENDE vorhanden, absteigend, dann VERTRAG_ID.
  Chart Ampel je Vertragsart (M, Art vorhanden, Arten sortiert); Chart Projekte: Summe Budget und
  Summe FC (FC_EUR_ENDE, sonst IST_EUR) je Projekt (M, Projekt vorhanden).
  Prognoseverlauf (ohne Filter): je Datenstand der Snapshots Summe FC_EUR_ENDE und Summe BUDGET_EUR.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_ampel as A  # noqa: E402
import reference_calc as C  # noqa: E402
import testdata_calc as T  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "dashboard.csv")

VARIANTEN = [
    ("ALLE", None, None, None),
    ("ART_ANUE", "EXTERN_ANUE", None, None),
    ("LIEF_L2", None, "L2", None),
    ("VERANTW_ZWEI", None, None, "Herr Zwei"),
    ("DL_EINS", "EXTERN_DL", None, "Frau Eins"),
]


def n(x):
    return x if x is not None else 0.0


def calc(art, lief, verantw):
    D = T.DATENSTAND
    res, _, _, mas, prs = C.calc_all(T.STAMM, D, {})
    _, vout, maout, _ = A.calc(T.STAMM, D, True)
    vmap = {v["VERTRAG_ID"]: v for v in T.STAMM["vertrag"]}
    pver = {p["PROJEKT_ID"]: p.get("VERANTWORTLICHER") for p in T.STAMM["projekt"]}
    rows = []
    for vid, k in res.items():
        r = dict(k)
        r["VERTRAG_ID"] = vid
        r.update(vout[vid])
        r["VERL_BEDARF"] = vmap[vid].get("VERL_BEDARF")
        rows.append(r)

    def maske(r):
        return ((art is None or r.get("VERTRAGSART") == art) and (lief is None or r.get("LIEFERANT_ID") == lief)
                and (verantw is None or pver.get(r.get("PROJEKT_ID")) == verantw))

    M = [r for r in rows if maske(r)]
    kpi = {}
    kpi["AKTIV"] = sum(1 for r in M if r["STATUS"] == "AKTIV")
    for a in ("ROT", "GELB", "GRAU"):
        kpi[a] = sum(1 for r in M if r["AMPEL"] == a)
    kpi["MA_KRIT"] = sum(1 for o in maout.values() if (o.get("ANZ_KRITISCH") or 0) > 0)
    B = [r for r in M if r["STATUS"] == "AKTIV" and r.get("BUDGET_EUR") is not None]
    sb = sum(r["BUDGET_EUR"] for r in B)
    kpi["VERBRAUCH"] = sum(n(r["IST_EUR"]) for r in B) / sb if sb else None
    kpi["ZEIT"] = sum(r["BUDGET_EUR"] * n(r.get("ZEIT_PCT")) for r in B) / sb if sb else None
    kpi["FC"] = sum(n(r["FC_EUR_ENDE"] if r.get("FC_EUR_ENDE") is not None else r["IST_EUR"]) for r in B) / sb \
        if sb else None
    kpi["MEHRKOSTEN"] = sum(n(r.get("MEHRKOSTEN_EUR")) for r in M if r["STATUS"] == "AKTIV")
    for key in ("UEBERFAELLIG", "E30", "E60", "E90", "A30", "A60", "A90"):
        kpi[key] = 0
    D = T.DATENSTAND
    for r in M:
        if r["STATUS"] not in ("AKTIV", "ENTWURF"):
            continue
        if ((r.get("VERL_BEDARF") or "") != "NEIN" and r.get("ENDE") is not None and r["ENDE"] > D
                and r.get("ENTSCHEIDUNG_BIS") is not None):
            t = (r["ENTSCHEIDUNG_BIS"] - D).days
            for key, lo, hi in (("UEBERFAELLIG", -10 ** 9, -1), ("E30", 0, 30), ("E60", 31, 60), ("E90", 61, 90)):
                if lo <= t <= hi:
                    kpi[key] += 1
        if r.get("START") is not None and r.get("ENDE") is not None:
            rk = r["REST_KT"]
            for key, lo, hi in (("A30", 0, 30), ("A60", 31, 60), ("A90", 61, 90)):
                if lo <= rk <= hi:
                    kpi[key] += 1

    top = {}
    ris = [r for r in M if r["AMPEL"] in ("ROT", "GELB", "GRAU")]
    top["TOP_RISIKO"] = [r["VERTRAG_ID"] for r in sorted(ris, key=lambda r: (-r["RISIKO_SCORE"], r["VERTRAG_ID"]))][:10]
    dl = [r for r in M if r.get("FC_DELTA_EUR_1M") is not None]
    top["TOP_DELTA"] = [r["VERTRAG_ID"] for r in sorted(dl, key=lambda r: (-abs(r["FC_DELTA_EUR_1M"]),
                                                                           r["VERTRAG_ID"]))][:5]
    ko = [r for r in M if r.get("FC_EUR_ENDE") is not None]
    top["TOP_KOSTEN"] = [r["VERTRAG_ID"] for r in sorted(ko, key=lambda r: (-r["FC_EUR_ENDE"], r["VERTRAG_ID"]))][:5]

    chart_art = {}
    for a in sorted({r["VERTRAGSART"] for r in M if r.get("VERTRAGSART")}):
        chart_art[a] = {x: sum(1 for r in M if r.get("VERTRAGSART") == a and r["AMPEL"] == x)
                        for x in ("ROT", "GELB", "GRAU", "GRUEN")}
    chart_proj = {}
    for p in sorted({r["PROJEKT_ID"] for r in M if r.get("PROJEKT_ID")}):
        mine = [r for r in M if r.get("PROJEKT_ID") == p]
        chart_proj[p] = {"BUDGET": sum(n(r.get("BUDGET_EUR")) for r in mine),
                         "FC": sum(n(r["FC_EUR_ENDE"] if r.get("FC_EUR_ENDE") is not None else r["IST_EUR"])
                                   for r in mine)}
    return kpi, top, chart_art, chart_proj, rows


def verlauf(rows):
    D = T.DATENSTAND
    snaps = [s for s in T.STAMM["snapshot"] if s["DATENSTAND"] != D]
    snaps += [{"DATENSTAND": D, "FC_EUR_ENDE": r.get("FC_EUR_ENDE"), "BUDGET_EUR": r.get("BUDGET_EUR")} for r in rows]
    out = {}
    for d in sorted({s["DATENSTAND"] for s in snaps}):
        mine = [s for s in snaps if s["DATENSTAND"] == d]
        out[d] = {"FC": sum(n(s.get("FC_EUR_ENDE")) for s in mine), "BUDGET": sum(n(s.get("BUDGET_EUR")) for s in mine)}
    return out


def build():
    out = ["ART;VARIANTE;SCHLUESSEL;FELD;WERT"]
    rows = None
    for var, art, lief, verantw in VARIANTEN:
        kpi, top, ca, cp, rows = calc(art, lief, verantw)
        for k in kpi:
            out.append("KPI;%s;%s;;%s" % (var, k, C.fmt(kpi[k])))
        for name, ids in top.items():
            out.append("COUNT_%s;%s;;;%d" % (name, var, len(ids)))
            for i, vid in enumerate(ids, 1):
                out.append("%s;%s;%d;VERTRAG_ID;%s" % (name, var, i, vid))
        out.append("COUNT_CHART_ART;%s;;;%d" % (var, len(ca)))
        for a in ca:
            for f in ("ROT", "GELB", "GRAU", "GRUEN"):
                out.append("CHART_ART;%s;%s;%s;%d" % (var, a, f, ca[a][f]))
        out.append("COUNT_CHART_PROJ;%s;;;%d" % (var, len(cp)))
        for p in cp:
            for f in ("BUDGET", "FC"):
                out.append("CHART_PROJ;%s;%s;%s;%s" % (var, p, f, C.fmt(cp[p][f])))
    v = verlauf(rows)
    out.append("COUNT_VERLAUF;ALLE;;;%d" % len(v))
    for d in v:
        for f in ("FC", "BUDGET"):
            out.append("VERLAUF;ALLE;%s;%s;%s" % (d.isoformat(), f, C.fmt(v[d][f])))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/dashboard.csv ist nicht aktuell -> python3 tools/reference_dashboard.py")
            return 1
        print("OK: Dashboard-Golden-File aktuell")
        return 0
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/dashboard.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
