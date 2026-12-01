"""Referenzimplementierung der Kennzahlen (Spezifikation fuer modCalc, docs Kap. 13/15). Phase 6a: Ist-Basis.

Erzeugt tests/golden/calc_kennzahlen.csv aus tools/testdata_calc.py. Format ART;VARIANTE;SCHLUESSEL;FELD;WERT:
  VERTRAG;<Var>;<VERTRAG_ID>;<Feld>;<Wert>         tbl_Kennzahl
  IST;<Var>;<VERTRAG_ID>|<PERIODE>;<Feld>;<Wert>   tbl_Forecast_Monat (TYP IST)
  MA;<Var>;<MA_ID>;<Feld>;<Wert>                   tbl_MA_Kennzahl
  PROJEKT;<Var>;<PROJEKT_ID>;<Feld>;<Wert>         tbl_Projekt_Kennzahl
  DATENSTAND;;<Fall>;D;<Datum>                     Ermittlung des Datenstands
  COUNT;<Var>;<Bereich>;;<Anzahl>
Varianten: STANDARD (Saison aus), SAISON (Saisonfaktoren aktiv). Zahlen mit bis zu 9 Nachkommastellen;
der VBA-Test vergleicht mit Toleranz 1e-6.

Regeln:
  - Datenstand D (immer ein Monatsende): manuell -> Monatsende des Datums; sonst Ende des letzten
    vollstaendig importierten Monats (Ende des CATS-Importzeitraums, wenn Monatsende, sonst Vormonat),
    hoechstens Ende des Vormonats von heute; ohne CATS-Import Ende des Vormonats.
  - Berechnet werden Vertraege mit AKTIV <> FALSCH und STATUS <> STORNIERT (doppelte ID: der erste).
    Schluessel (Vertrag, Mitarbeiter, Projekt) werden exakt verglichen.
  - Ist = tbl_CATS_Monat mit Periode <= D; OFFEN und IGNORIEREN gehoeren zu keinem Vertrag.
  - AT(m) = Arbeitstage des Monats innerhalb der Laufzeit und bis D. Abgeschlossene Monate = Monate mit
    AT(m) > 0 bis D (n). Rate(W) = Summe PT / Summe AT*S ueber W; W3/W6 = letzte 3/6, Wg = alle;
    n < 6 -> R6 = Rg, n < 3 -> R3 = Rg; n = 0 -> leer. PT ausserhalb der Laufzeit zaehlt im Ist, nicht in der Rate.
  - SOLL_PT: Summe Auslastung x Arbeitstage(Zuordnung ∩ Laufzeit bis D) ueber aktive Zuordnungen mit
    gepflegter Auslastung; sonst BUDGET_PT x ZEIT_PCT.
  - Trend: Monatsraten PT/AT der letzten bis zu 6 abgeschlossenen Monate (mind. 3), Steigung der
    Regressionsgeraden / Mittelwert; > Schwelle STEIGEND, < -Schwelle FALLEND, sonst STABIL
    (Mittelwert 0 -> STABIL, Steigung leer).
  - Division durch 0 -> leer. BURN_INDEX nur bei ZEIT_PCT >= BURN_MIN_ZEIT_PCT.
  - Ist-Monatsreihe: Perioden von Start bis D und alle Perioden <= D mit Buchungen; kumuliert.
  - Mitarbeiter mit aktiver Zuordnung oder Ist auf berechneten Vertraegen: Anzahl Vertraege mit aktiver
    Zuordnung und Laufzeit am D, Ist PT/EUR (Perioden <= D), Auslastung = Ist-PT der letzten 3 Monate auf
    Vertraegen mit gepflegter Auslastung / Soll-PT (Auslastung x Arbeitstage im 3-Monats-Fenster, Zuordnung
    und Laufzeit), leer ohne Soll.
  - Projekte: alle aus tbl_Projekt und die der berechneten Vertraege; Budget, Summe Vertragsbudgets,
    Ist EUR, Anzahl Vertraege.
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_calendar as K  # noqa: E402
import testdata_calc as T  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "calc_kennzahlen.csv")
FMAP = K.day_factor_map(T.LAND, range(2025, 2029))


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        s = ("%.9f" % v).rstrip("0").rstrip(".")
        return "0" if s in ("", "-0") else s
    return str(v)


def q(s):
    """CSV-Feld: Werte mit Semikolon oder Anfuehrungszeichen in Anfuehrungszeichen (z. B. MA_NAMEN)"""
    return '"' + s.replace('"', '""') + '"' if (";" in s or '"' in s) else s


def per(d):
    return d.year * 100 + d.month


def m_start(p):
    return dt.date(p // 100, p % 100, 1)


def m_end(p):
    y, m = p // 100, p % 100
    return (dt.date(y + (m == 12), m % 12 + 1, 1)) - dt.timedelta(days=1)


def next_per(p):
    return p + 1 if p % 100 < 12 else (p // 100 + 1) * 100 + 1


def prev_per(p):
    return p - 1 if p % 100 > 1 else (p // 100 - 1) * 100 + 12


def at(von, bis):
    return K.workdays(von, bis, FMAP) if von <= bis else 0.0


def datenstand(manuell, cats_bis, heute):
    if manuell:
        return m_end(per(manuell))
    cap = m_start(per(heute)) - dt.timedelta(days=1)
    if not cats_bis:
        return cap
    d = cats_bis if cats_bis == m_end(per(cats_bis)) else m_start(per(cats_bis)) - dt.timedelta(days=1)
    return min(d, cap)


def div(a, b):
    return a / b if a is not None and b else None


def active(z):
    return z.get("AKTIV") is not False


def calc_vertrag(v, zus, monat, D, saison):
    S, E = v["START"], v["ENDE"]
    o = {k: v.get(k) for k in ("PROJEKT_ID", "LIEFERANT_ID", "VERTRAGSART", "STATUS", "BEZEICHNUNG", "START", "ENDE",
                               "BUDGET_PT", "BUDGET_EUR")}
    o["DATENSTAND"] = D
    pd = per(D)
    pts = {}
    eurs = {}
    for r in monat:
        if r["PERIODE"] <= pd:
            pts[r["PERIODE"]] = pts.get(r["PERIODE"], 0.0) + r["PT"]
            if r["EUR"] is not None:
                eurs[r["PERIODE"]] = eurs.get(r["PERIODE"], 0.0) + r["EUR"]
    o["IST_PT"] = sum(pts.values())
    o["IST_EUR"] = sum(eurs.values())
    o["VERBRAUCH_PT_PCT"] = div(o["IST_PT"], v["BUDGET_PT"])
    o["VERBRAUCH_EUR_PCT"] = div(o["IST_EUR"], v["BUDGET_EUR"])
    o["REST_PT"] = v["BUDGET_PT"] - o["IST_PT"] if v["BUDGET_PT"] is not None else None
    o["REST_EUR"] = v["BUDGET_EUR"] - o["IST_EUR"] if v["BUDGET_EUR"] is not None else None
    ist_rows = []
    if S is None or E is None:
        for f in ("ENTSCHEIDUNG_BIS", "LAUFZEIT_AT", "VERGANGEN_AT", "REST_AT", "REST_KT", "ZEIT_PCT", "SOLL_PT",
                  "BURN_INDEX", "AVG_PT_MONAT", "AVG_EUR_MONAT", "RATE_3M", "RATE_6M", "RATE_GES", "TREND",
                  "TREND_STEIGUNG"):
            o[f] = None
        periods = sorted(pts)
    else:
        kuend = v.get("KUEND_FRIST_TAGE") or 0
        vorlauf = v.get("BESCHAFF_VORLAUF_TAGE")
        vorlauf = T.BESCHAFF_VORLAUF_TAGE if vorlauf is None else vorlauf
        o["ENTSCHEIDUNG_BIS"] = E - dt.timedelta(days=kuend + vorlauf)
        o["LAUFZEIT_AT"] = at(S, E)
        o["VERGANGEN_AT"] = at(S, min(D, E))
        o["REST_AT"] = at(max(D + dt.timedelta(days=1), S), E)
        o["REST_KT"] = (E - D).days
        o["ZEIT_PCT"] = div(o["VERGANGEN_AT"], o["LAUFZEIT_AT"])
        soll, gepflegt = 0.0, False
        for z in zus:
            if active(z) and z.get("AUSLASTUNG_PCT") is not None:
                gepflegt = True
                von = max(S, z["GUELTIG_AB"] or S)
                bis = min(D, E, z["GUELTIG_BIS"] or E)
                soll += z["AUSLASTUNG_PCT"] * at(von, bis)
        if gepflegt:
            o["SOLL_PT"] = soll
        else:
            o["SOLL_PT"] = v["BUDGET_PT"] * o["ZEIT_PCT"] if v["BUDGET_PT"] is not None and o["ZEIT_PCT"] is not None \
                else None
        o["BURN_INDEX"] = div(o["VERBRAUCH_PT_PCT"], o["ZEIT_PCT"]) \
            if o["ZEIT_PCT"] is not None and o["ZEIT_PCT"] >= T.BURN_MIN_ZEIT_PCT else None
        ms = []
        p = per(S)
        while p <= min(pd, per(E)):
            a = at(max(S, m_start(p)), min(E, m_end(p), D))
            if a > 0:
                ms.append((p, a))
            p = next_per(p)

        def rate(w):
            den = sum(a * saison.get(p % 100, 1.0) for p, a in w)
            return sum(pts.get(p, 0.0) for p, _ in w) / den if den else None
        n = len(ms)
        if n:
            rg = rate(ms)
            o["RATE_GES"] = rg
            o["RATE_6M"] = rate(ms[-6:]) if n >= 6 else rg
            o["RATE_3M"] = rate(ms[-3:]) if n >= 3 else rg
            o["AVG_PT_MONAT"] = sum(pts.get(p, 0.0) for p, _ in ms) / n
            o["AVG_EUR_MONAT"] = sum(eurs.get(p, 0.0) for p, _ in ms) / n
        else:
            for f in ("RATE_GES", "RATE_6M", "RATE_3M", "AVG_PT_MONAT", "AVG_EUR_MONAT"):
                o[f] = None
        tr = [pts.get(p, 0.0) / a for p, a in ms[-6:]]
        if len(tr) >= 3:
            k = len(tr)
            mx = (k - 1) / 2.0
            my = sum(tr) / k
            slope = sum((i - mx) * (y - my) for i, y in enumerate(tr)) / sum((i - mx) ** 2 for i in range(k))
            if my == 0:
                o["TREND"], o["TREND_STEIGUNG"] = "STABIL", None
            else:
                rel = slope / my
                o["TREND_STEIGUNG"] = rel
                o["TREND"] = "STEIGEND" if rel > T.TREND_SCHWELLE else ("FALLEND" if rel < -T.TREND_SCHWELLE else "STABIL")
        else:
            o["TREND"], o["TREND_STEIGUNG"] = None, None
        periods = set(p for p in pts)
        p = per(S)
        while p <= pd:
            periods.add(p)
            p = next_per(p)
        periods = sorted(periods)
    kp = ke = 0.0
    for p in periods:
        kp += pts.get(p, 0.0)
        ke += eurs.get(p, 0.0)
        ist_rows.append((p, {"PT": pts.get(p, 0.0), "EUR": eurs.get(p, 0.0), "KUM_PT": kp, "KUM_EUR": ke,
                             "BUDGET_PT": v["BUDGET_PT"], "BUDGET_EUR": v["BUDGET_EUR"]}))
    return o, ist_rows


def calc_all(stamm, D, saison):
    vs, seen = [], set()
    for v in stamm["vertrag"]:   # doppelte VERTRAG_ID: der erste Eintrag gilt
        if v.get("AKTIV") is not False and (v.get("STATUS") or "").upper() != "STORNIERT" and v["VERTRAG_ID"] not in seen:
            vs.append(v)
            seen.add(v["VERTRAG_ID"])
    ids = {v["VERTRAG_ID"] for v in vs}
    names = {m["MA_ID"]: m for m in stamm["mitarbeiter"]}
    res, ist = {}, {}
    for v in vs:
        zus = [z for z in stamm["zuordnung"] if z["VERTRAG_ID"] == v["VERTRAG_ID"]]
        mon = [r for r in stamm["monat"] if r["VERTRAG_ID"] == v["VERTRAG_ID"]]
        o, rows = calc_vertrag(v, zus, mon, D, saison)
        o["MA_NAMEN"] = "; ".join(sorted(names[z["MA_ID"]]["NACHNAME"] + ", " + names[z["MA_ID"]]["VORNAME"]
                                        for z in zus if active(z) and z["MA_ID"] in names))
        res[v["VERTRAG_ID"]] = o
        for p, r in rows:
            ist["%s|%d" % (v["VERTRAG_ID"], p)] = r
    # Mitarbeiter
    vmap = {v["VERTRAG_ID"]: v for v in vs}
    pd = per(D)
    p3 = prev_per(prev_per(pd))    # 3-Monats-Fenster: Periode von D und die zwei davor
    w_von = m_start(p3)
    mas = {}
    for z in stamm["zuordnung"]:
        if active(z) and z["VERTRAG_ID"] in ids:
            mas.setdefault(z["MA_ID"], []).append(z)
    for r in stamm["monat"]:
        if r["VERTRAG_ID"] in ids and r["PERIODE"] <= pd and r["MA_ID"]:
            mas.setdefault(r["MA_ID"], [])
    ma_out = {}
    for ma, zs in mas.items():
        m = names.get(ma, {})
        anz = set()
        soll = 0.0
        mit_soll = set()
        for z in zs:
            v = vmap[z["VERTRAG_ID"]]
            if v["START"] and v["ENDE"] and v["START"] <= D <= v["ENDE"] and \
                    (z["GUELTIG_AB"] or D) <= D <= (z["GUELTIG_BIS"] or D):
                anz.add(v["VERTRAG_ID"])
            if z.get("AUSLASTUNG_PCT") is not None and v["START"] and v["ENDE"]:
                von = max(w_von, v["START"], z["GUELTIG_AB"] or w_von)
                bis = min(D, v["ENDE"], z["GUELTIG_BIS"] or D)
                soll += z["AUSLASTUNG_PCT"] * at(von, bis)
                mit_soll.add(v["VERTRAG_ID"])
        rows = [r for r in stamm["monat"] if r["MA_ID"] == ma and r["VERTRAG_ID"] in ids and r["PERIODE"] <= pd]
        ist_pt = sum(r["PT"] for r in rows)
        ist_eur = sum(r["EUR"] for r in rows if r["EUR"] is not None)
        pt3 = sum(r["PT"] for r in rows if r["PERIODE"] >= p3 and r["VERTRAG_ID"] in mit_soll)
        ma_out[ma] = {"NAME": m.get("NACHNAME", "") + ", " + m.get("VORNAME", ""), "MA_ART": m.get("MA_ART"),
                      "DATENSTAND": D, "ANZ_VERTRAEGE_AKTIV": len(anz), "IST_PT": ist_pt, "IST_EUR": ist_eur,
                      "AUSLASTUNG_PCT": pt3 / soll if soll else None}
    # Projekte
    pr = {p["PROJEKT_ID"]: p for p in stamm["projekt"]}
    pids = sorted(set(pr) | {v["PROJEKT_ID"] for v in vs if v.get("PROJEKT_ID")})
    pr_out = {}
    for pid in pids:
        p = pr.get(pid, {})
        mine = [v for v in vs if v.get("PROJEKT_ID") == pid]
        pr_out[pid] = {"PROJEKTNAME": p.get("PROJEKTNAME"), "VERANTWORTLICHER": p.get("VERANTWORTLICHER"),
                       "DATENSTAND": D, "BUDGET_EUR": p.get("BUDGET_EUR"),
                       "SUMME_VERTRAGSBUDGET_EUR": sum(v["BUDGET_EUR"] or 0.0 for v in mine),
                       "IST_EUR": sum(res[v["VERTRAG_ID"]]["IST_EUR"] for v in mine), "ANZ_VERTRAEGE": len(mine)}
    return res, ist, ma_out, pr_out


VERTRAG_FELDER = ("PROJEKT_ID", "LIEFERANT_ID", "VERTRAGSART", "STATUS", "BEZEICHNUNG", "MA_NAMEN", "DATENSTAND",
                  "START", "ENDE", "ENTSCHEIDUNG_BIS", "LAUFZEIT_AT", "VERGANGEN_AT", "REST_AT", "REST_KT",
                  "ZEIT_PCT", "BUDGET_PT", "BUDGET_EUR", "IST_PT", "IST_EUR", "VERBRAUCH_PT_PCT",
                  "VERBRAUCH_EUR_PCT", "REST_PT", "REST_EUR", "SOLL_PT", "BURN_INDEX", "AVG_PT_MONAT",
                  "AVG_EUR_MONAT", "RATE_3M", "RATE_6M", "RATE_GES", "TREND", "TREND_STEIGUNG")
IST_FELDER = ("PT", "EUR", "KUM_PT", "KUM_EUR", "BUDGET_PT", "BUDGET_EUR")
MA_FELDER = ("NAME", "MA_ART", "DATENSTAND", "ANZ_VERTRAEGE_AKTIV", "IST_PT", "IST_EUR", "AUSLASTUNG_PCT")
PROJEKT_FELDER = ("PROJEKTNAME", "VERANTWORTLICHER", "DATENSTAND", "BUDGET_EUR", "SUMME_VERTRAGSBUDGET_EUR",
                  "IST_EUR", "ANZ_VERTRAEGE")


def build():
    out = ["ART;VARIANTE;SCHLUESSEL;FELD;WERT"]
    for i, (man, bis, heute, exp) in enumerate(T.DATENSTAND_FAELLE, 1):
        d = datenstand(man, bis, heute)
        assert d == exp, (i, d, exp)
        out.append("DATENSTAND;;%d;D;%s" % (i, fmt(d)))
    for var, saison in (("STANDARD", {}), ("SAISON", T.SAISON)):
        res, ist, mas, prs = calc_all(T.STAMM, T.DATENSTAND, saison)
        for name, d in (("VERTRAG", res), ("IST", ist), ("MA", mas), ("PROJEKT", prs)):
            out.append("COUNT;%s;%s;;%d" % (var, name, len(d)))
        for k in sorted(res):
            for f in VERTRAG_FELDER:
                out.append("VERTRAG;%s;%s;%s;%s" % (var, k, f, q(fmt(res[k].get(f)))))
        for k in sorted(ist):
            for f in IST_FELDER:
                out.append("IST;%s;%s;%s;%s" % (var, k, f, fmt(ist[k][f])))
        for k in sorted(mas):
            for f in MA_FELDER:
                out.append("MA;%s;%s;%s;%s" % (var, k, f, q(fmt(mas[k][f]))))
        for k in sorted(prs):
            for f in PROJEKT_FELDER:
                out.append("PROJEKT;%s;%s;%s;%s" % (var, k, f, q(fmt(prs[k][f]))))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/calc_kennzahlen.csv ist nicht aktuell -> python3 tools/reference_calc.py")
            return 1
        print("OK: Kennzahlen-Golden-File aktuell")
        return 0
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/calc_kennzahlen.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
