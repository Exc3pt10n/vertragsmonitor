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
  Forecast (6b, docs Kap. 13):
  - Overrides gelten, solange GUELTIG_BIS >= D; je Art der letzte. ENDE_EFF = min(Ende, Override ENDE_EINSATZ,
    max ueber aktive Zuordnungen von min(Gueltig bis, Austritt des MA)); ohne Zuordnung das Vertragsende.
  - Ende <= D: Methode IST (Forecast = Ist). Start > D oder n = 0: PLAN (Rate = r_plan). Sonst GEWICHTET:
    r_ist = 0,5*R3 + 0,3*R6 + 0,2*Rg, alpha = min(1; n / FC_MIN_MONATE_IST), r = alpha*r_ist + (1-alpha)*r_plan.
    r_plan = Summe gepflegter Auslastungen der aktiven Zuordnungen am Stichtag max(D+1, Start), sonst
    BUDGET_PT / LAUFZEIT_AT, sonst 0. Override RATE ersetzt r (OVERRIDE_RATE); END_PT verteilt
    max(0; Wert - Ist) nach Gewicht AT*S auf die Restmonate (OVERRIDE_PT, Korridor = Forecast).
  - Monat m von D+1 bis ENDE_EFF: AT_rest(m) = Arbeitstage ab max(D+1, Start, Monatsanfang) bis
    min(ENDE_EFF, Monatsende); FC_PT = r * AT_rest * S; FC_EUR = FC_PT * Tagessatz am ersten gezaehlten Tag
    (gueltige Kondition mit spaetestem Ab, sonst die letzte vorher begonnene, sonst die erste; ohne Kondition
    leer -> FC_EUR_ENDE leer).
  - Korridor: Raten {r, R3, R6, Rg} (nur r, wenn nicht begonnen) -> Ist + min/max * Summe AT_rest*S.
  - Reichweite: Ist > Budget -> D; sonst Monat, in dem das kumulierte Ist+FC das Budget uebersteigt, linear
    ueber die Arbeitstage interpoliert; PT und EUR, das fruehere Datum; sonst leer.
  - RESTREICHWEITE_MONATE = max(0; REST_PT) / (RATE_FC * LAUFZEIT_AT / Laufzeitmonate); leer ohne Rate.
  - Budgettrend: FC_EUR_ENDE minus Snapshot mit dem spaetesten Datenstand vor D (1M) bzw. <= Monatsende
    3 Monate vor D (3M); Prozent bezogen auf den alten Wert (alter Wert 0 -> leer).
  - Mitarbeiter: FC = Ist + Anteil am Rest-Forecast der Vertraege mit aktiver Zuordnung am Stichtag
    (Anteil nach Auslastung, wenn bei allen gepflegt, sonst gleich). Projekte: FC_EUR = Summe FC_EUR_ENDE
    (ohne Forecast-EUR: Ist), Mehrkosten = Summe.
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
        o["_MS"] = ms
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


FC_FELDER = ("ENDE_EFF", "RATE_FC", "FC_PT_ENDE", "FC_EUR_ENDE", "FC_PT_MIN", "FC_PT_MAX", "FC_ABW_PT",
             "FC_ABW_EUR", "FC_ABW_PCT", "MEHRKOSTEN_EUR", "PT_UEBERSCHREITUNG", "REICHWEITE_DATUM",
             "RESTREICHWEITE_MONATE", "FC_METHODE", "OVERRIDE_AKTIV", "FC_DELTA_EUR_1M", "FC_DELTA_PCT_1M",
             "FC_DELTA_EUR_3M", "FC_DELTA_PCT_3M")


def satz_am(konds, d):
    """Tagessatz am Tag d: gueltige Kondition (spaetestes Ab); sonst letzte vorher begonnene; sonst die erste."""
    if not konds:
        return None
    ok = [k for k in konds if k["GUELTIG_AB"] <= d and (k["GUELTIG_BIS"] is None or d <= k["GUELTIG_BIS"])]
    if ok:
        return max(ok, key=lambda k: k["GUELTIG_AB"])["TAGESSATZ"]
    vor = [k for k in konds if k["GUELTIG_AB"] <= d]
    if vor:
        return max(vor, key=lambda k: k["GUELTIG_AB"])["TAGESSATZ"]
    return min(konds, key=lambda k: k["GUELTIG_AB"])["TAGESSATZ"]


def datum_bei(von, ziel_at):
    """erster Tag ab von, an dem die kumulierten Arbeitstage ziel_at erreichen"""
    d, cum = von, 0.0
    while True:
        if d.weekday() < 5:
            cum += 1.0 - FMAP.get(d, 0.0)
            if cum >= ziel_at - 1e-9:
                return d
        d += dt.timedelta(days=1)


def forecast(v, o, zus, konds, ovs, names, D, saison):
    f = {k: None for k in FC_FELDER}
    f["OVERRIDE_AKTIV"] = False
    S, E = v["START"], v["ENDE"]
    if S is None or E is None:
        return f, []
    ist_pt, ist_eur = o["IST_PT"], o["IST_EUR"]
    bpt, beur = v["BUDGET_PT"], v["BUDGET_EUR"]
    ov = {}
    for x in ovs:                                  # gueltige Overrides; je Art gilt der letzte
        if x["GUELTIG_BIS"] is None or x["GUELTIG_BIS"] >= D:
            ov[x["ART"]] = x["WERT"]
    akt = [z for z in zus if active(z)]
    ende = E
    if "ENDE_EINSATZ" in ov:
        ende = min(ende, ov["ENDE_EINSATZ"])
    if akt:
        ende = min(ende, max(min(z["GUELTIG_BIS"] or E, names.get(z["MA_ID"], {}).get("AUSTRITT") or E) for z in akt))
    f["ENDE_EFF"] = ende
    rows = []
    if E <= D:
        f["FC_METHODE"] = "IST"
        f["FC_PT_ENDE"], f["FC_EUR_ENDE"] = ist_pt, ist_eur
        f["FC_PT_MIN"] = f["FC_PT_MAX"] = ist_pt
    else:
        ms = o["_MS"]
        n = len(ms)
        stichtag = max(D + dt.timedelta(days=1), S)
        ausl = [z["AUSLASTUNG_PCT"] for z in akt if z.get("AUSLASTUNG_PCT") is not None
                and (z["GUELTIG_AB"] or stichtag) <= stichtag <= (z["GUELTIG_BIS"] or stichtag)]
        if ausl:
            r_plan = sum(ausl)
        elif bpt is not None and o["LAUFZEIT_AT"]:
            r_plan = bpt / o["LAUFZEIT_AT"]
        else:
            r_plan = 0.0
        if S > D or n == 0:
            r, f["FC_METHODE"] = r_plan, "PLAN"
        else:
            w3, w6, wg = T.FC_GEWICHTE
            r_ist = w3 * o["RATE_3M"] + w6 * o["RATE_6M"] + wg * o["RATE_GES"]
            alpha = min(1.0, n / T.FC_MIN_MONATE_IST)
            r, f["FC_METHODE"] = alpha * r_ist + (1 - alpha) * r_plan, "GEWICHTET"
        if "RATE" in ov:
            r, f["FC_METHODE"] = ov["RATE"], "OVERRIDE_RATE"
        mon = []                                   # (Periode, AT_rest, Gewicht AT*S, Satz, Beginn)
        p = per(D + dt.timedelta(days=1))
        while ende > D and p <= per(ende):
            von = max(D + dt.timedelta(days=1), S, m_start(p))
            a = at(von, min(ende, m_end(p)))
            if a > 0:
                mon.append((p, a, a * saison.get(p % 100, 1.0), satz_am(konds, von), von))
            p = next_per(p)
        sw = sum(x[2] for x in mon)
        if "END_PT" in ov and mon:
            rest = max(0.0, ov["END_PT"] - ist_pt)
            r, f["FC_METHODE"] = rest / sw, "OVERRIDE_PT"
        f["OVERRIDE_AKTIV"] = f["FC_METHODE"].startswith("OVERRIDE") or ("ENDE_EINSATZ" in ov and ov["ENDE_EINSATZ"] < E)
        f["RATE_FC"] = r
        kp, ke = ist_pt, ist_eur
        fc_eur_ok = True
        for p, a, w, satz, _ in mon:
            fpt = r * w
            feur = fpt * satz if satz is not None else None
            kp += fpt
            if feur is None:
                fc_eur_ok = False
            ke = ke + feur if (ke is not None and feur is not None) else None
            rows.append((p, {"PT": fpt, "EUR": feur, "KUM_PT": kp, "KUM_EUR": ke, "BUDGET_PT": bpt, "BUDGET_EUR": beur}))
        f["FC_PT_ENDE"] = kp
        f["FC_EUR_ENDE"] = ke if fc_eur_ok else None
        if f["FC_METHODE"] == "OVERRIDE_PT" or not mon:
            f["FC_PT_MIN"] = f["FC_PT_MAX"] = kp
        else:
            rs = [r] + ([o["RATE_3M"], o["RATE_6M"], o["RATE_GES"]] if n and S <= D else [])
            f["FC_PT_MIN"] = ist_pt + min(rs) * sw
            f["FC_PT_MAX"] = ist_pt + max(rs) * sw
        # Reichweite: Budget PT bzw. EUR erschoepft (frueheres Datum)
        dates = []
        for budget, start, key in ((bpt, ist_pt, 0), (beur, ist_eur, 1)):
            if budget is None:
                continue
            if start > budget:
                dates.append(D)
                continue
            cum = start
            for (p, a, w, satz, von), (_, row) in zip(mon, rows):
                val = row["PT"] if key == 0 else row["EUR"]
                if val is None:
                    break
                if val > 0 and cum + val > budget:
                    dates.append(datum_bei(von, (budget - cum) / val * a))
                    break
                cum += val
        f["REICHWEITE_DATUM"] = min(dates) if dates else None
        if f["RATE_FC"] and o["REST_PT"] is not None and o["LAUFZEIT_AT"]:
            monate = (E.year - S.year) * 12 + E.month - S.month + 1
            f["RESTREICHWEITE_MONATE"] = max(0.0, o["REST_PT"]) / (f["RATE_FC"] * o["LAUFZEIT_AT"] / monate)
    if bpt is not None:
        f["FC_ABW_PT"] = f["FC_PT_ENDE"] - bpt
        f["PT_UEBERSCHREITUNG"] = max(0.0, f["FC_ABW_PT"])
    if beur is not None and f["FC_EUR_ENDE"] is not None:
        f["FC_ABW_EUR"] = f["FC_EUR_ENDE"] - beur
        f["FC_ABW_PCT"] = div(f["FC_ABW_EUR"], beur)
        f["MEHRKOSTEN_EUR"] = max(0.0, f["FC_ABW_EUR"])
    return f, rows


def budgettrend(f, snaps, D):
    """Veraenderung FC_EUR_ENDE gegenueber dem letzten Snapshot vor D und dem Snapshot 3 Monate vor D"""
    if f["FC_EUR_ENDE"] is None:
        return
    vor = [x for x in snaps if x["DATENSTAND"] < D]
    ref3 = m_end(prev_per(prev_per(prev_per(per(D)))))
    for key, cand in (("1M", vor), ("3M", [x for x in vor if x["DATENSTAND"] <= ref3])):
        if cand:
            alt = max(cand, key=lambda x: x["DATENSTAND"])["FC_EUR_ENDE"]
            f["FC_DELTA_EUR_" + key] = f["FC_EUR_ENDE"] - alt
            f["FC_DELTA_PCT_" + key] = div(f["FC_DELTA_EUR_" + key], alt)


JAHR_FELDER = ("ZIEL_PT", "IST_PT", "FC_PT", "ABW_PT", "QUOTE", "REST_PT", "REST_AT", "BEDARF_PT_AT", "STATUS")


def jahre(v, o, ist, fc, ziele, D):
    """Jahresziele (docs Kap. 13a): je Kalenderjahr der Laufzeit Ist, Forecast und Ziel-PT.
    IST_PT = Ist-Monatswerte des Jahres (bis Periode D); FC_PT = IST_PT + Forecast-Monate des Jahres;
    ABW_PT = FC_PT - ZIEL_PT; QUOTE = FC_PT / ZIEL_PT; REST_PT = ZIEL_PT - IST_PT;
    REST_AT = Arbeitstage von max(D+1, Start, 01.01.) bis min(Ende, 31.12.); BEDARF_PT_AT = REST_PT / REST_AT;
    STATUS ABGESCHLOSSEN (31.12. <= D), GEPLANT (01.01. > D), sonst LAUFEND.
    Kennzahlen des Vertrags: JAHR_* fuer das Kalenderjahr von D (leer, wenn die Laufzeit es nicht beruehrt)."""
    out = {}
    vid = v["VERTRAG_ID"]
    for f in ("JAHR", "JAHR_ZIEL_PT", "JAHR_IST_PT", "JAHR_FC_PT", "JAHR_ABW_PT", "JAHR_QUOTE", "JAHR_BEDARF_PT_AT"):
        o[f] = None
    S, E = v["START"], v["ENDE"]
    if S is None or E is None:
        return out
    zmap = {}
    for z in ziele:                        # Ziel des Vertrags = Summe ueber seine Personen (und Altbestand ohne Person)
        zmap[z["JAHR"]] = zmap.get(z["JAHR"], 0.0) + z["ZIEL_PT"]
    for y in range(S.year, E.year + 1):
        ip = sum(r["PT"] for k, r in ist.items() if k.startswith(vid + "|") and int(k.split("|")[1]) // 100 == y)
        fp = ip + sum(r["PT"] for k, r in fc.items() if k.startswith(vid + "|") and int(k.split("|")[1]) // 100 == y)
        ziel = zmap.get(y)
        j0, j1 = dt.date(y, 1, 1), dt.date(y, 12, 31)
        von, bis = max(D + dt.timedelta(days=1), S, j0), min(E, j1)
        rat = at(von, bis) if von <= bis else 0.0
        r = {"ZIEL_PT": ziel, "IST_PT": ip, "FC_PT": fp,
             "ABW_PT": fp - ziel if ziel is not None else None,
             "QUOTE": div(fp, ziel), "REST_PT": ziel - ip if ziel is not None else None, "REST_AT": rat,
             "BEDARF_PT_AT": (ziel - ip) / rat if ziel is not None and rat > 0 else None,
             "STATUS": "ABGESCHLOSSEN" if j1 <= D else ("GEPLANT" if j0 > D else "LAUFEND")}
        out["%s|%d" % (vid, y)] = r
        if y == D.year:
            o["JAHR"] = y
            for f in ("ZIEL_PT", "IST_PT", "FC_PT", "ABW_PT", "QUOTE", "BEDARF_PT_AT"):
                o["JAHR_" + f] = r[f]
    return out


def calc_all(stamm, D, saison):
    vs, seen = [], set()
    for v in stamm["vertrag"]:   # doppelte VERTRAG_ID: der erste Eintrag gilt
        if v.get("AKTIV") is not False and (v.get("STATUS") or "").upper() != "STORNIERT" and v["VERTRAG_ID"] not in seen:
            vs.append(v)
            seen.add(v["VERTRAG_ID"])
    ids = {v["VERTRAG_ID"] for v in vs}
    names = {m["MA_ID"]: m for m in stamm["mitarbeiter"]}
    res, ist, fc, jahr = {}, {}, {}, {}
    for v in vs:
        zus = [z for z in stamm["zuordnung"] if z["VERTRAG_ID"] == v["VERTRAG_ID"]]
        mon = [r for r in stamm["monat"] if r["VERTRAG_ID"] == v["VERTRAG_ID"]]
        o, rows = calc_vertrag(v, zus, mon, D, saison)
        konds = [k for k in stamm.get("kondition", []) if k["VERTRAG_ID"] == v["VERTRAG_ID"]]
        ovs = [x for x in stamm.get("fcoverride", []) if x["VERTRAG_ID"] == v["VERTRAG_ID"]]
        f, frows = forecast(v, o, zus, konds, ovs, names, D, saison)
        budgettrend(f, [x for x in stamm.get("snapshot", []) if x["VERTRAG_ID"] == v["VERTRAG_ID"]], D)
        o.update(f)
        o.pop("_MS", None)
        for p, r in frows:
            fc["%s|%d" % (v["VERTRAG_ID"], p)] = r
        o["MA_NAMEN"] = "; ".join(sorted(names[z["MA_ID"]]["NACHNAME"] + ", " + names[z["MA_ID"]]["VORNAME"]
                                        for z in zus if active(z) and z["MA_ID"] in names))
        res[v["VERTRAG_ID"]] = o
        for p, r in rows:
            ist["%s|%d" % (v["VERTRAG_ID"], p)] = r
        jahr.update(jahre(v, o, {k: r for k, r in ist.items() if k.startswith(v["VERTRAG_ID"] + "|")},
                          {k: r for k, r in fc.items() if k.startswith(v["VERTRAG_ID"] + "|")},
                          [z for z in stamm.get("jahresziel", []) if z["VERTRAG_ID"] == v["VERTRAG_ID"]], D))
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
    # Rest-Forecast je Vertrag auf die am Stichtag aktiven Zuordnungen verteilen (Auslastung, sonst gleich)
    fc_ma = {}
    for v in vs:
        o = res[v["VERTRAG_ID"]]
        if v["START"] is None or v["ENDE"] is None or o["FC_PT_ENDE"] is None:
            continue
        rpt = o["FC_PT_ENDE"] - o["IST_PT"]
        reur = (o["FC_EUR_ENDE"] - o["IST_EUR"]) if o["FC_EUR_ENDE"] is not None else 0.0
        st = max(D + dt.timedelta(days=1), v["START"])
        zs = [z for z in stamm["zuordnung"] if z["VERTRAG_ID"] == v["VERTRAG_ID"] and active(z)
              and (z["GUELTIG_AB"] or st) <= st <= (z["GUELTIG_BIS"] or st)]
        if not zs:
            continue
        ws = [z.get("AUSLASTUNG_PCT") for z in zs]
        if any(w is None for w in ws) or sum(ws) <= 0:
            ws = [1.0] * len(zs)
        for z, w in zip(zs, ws):
            a = fc_ma.setdefault(z["MA_ID"], [0.0, 0.0])
            a[0] += rpt * w / sum(ws)
            a[1] += reur * w / sum(ws)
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
                      "AUSLASTUNG_PCT": pt3 / soll if soll else None,
                      "FC_PT": ist_pt + fc_ma.get(ma, [0.0, 0.0])[0], "FC_EUR": ist_eur + fc_ma.get(ma, [0.0, 0.0])[1]}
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
                       "IST_EUR": sum(res[v["VERTRAG_ID"]]["IST_EUR"] for v in mine), "ANZ_VERTRAEGE": len(mine),
                       "FC_EUR": sum(res[v["VERTRAG_ID"]]["FC_EUR_ENDE"] if res[v["VERTRAG_ID"]]["FC_EUR_ENDE"] is not None
                                     else res[v["VERTRAG_ID"]]["IST_EUR"] for v in mine),
                       "MEHRKOSTEN_EUR": sum(res[v["VERTRAG_ID"]]["MEHRKOSTEN_EUR"] or 0.0 for v in mine)}
    calc_all.jahr = jahr       # Jahreszeilen (Golden JAHR), ohne die Rueckgabe aller Aufrufer zu aendern
    return res, ist, fc, ma_out, pr_out


VERTRAG_FELDER = ("PROJEKT_ID", "LIEFERANT_ID", "VERTRAGSART", "STATUS", "BEZEICHNUNG", "MA_NAMEN", "DATENSTAND",
                  "START", "ENDE", "ENTSCHEIDUNG_BIS", "LAUFZEIT_AT", "VERGANGEN_AT", "REST_AT", "REST_KT",
                  "ZEIT_PCT", "BUDGET_PT", "BUDGET_EUR", "IST_PT", "IST_EUR", "VERBRAUCH_PT_PCT",
                  "VERBRAUCH_EUR_PCT", "REST_PT", "REST_EUR", "SOLL_PT", "BURN_INDEX", "AVG_PT_MONAT",
                  "AVG_EUR_MONAT", "RATE_3M", "RATE_6M", "RATE_GES", "TREND", "TREND_STEIGUNG") + FC_FELDER + \
    ("JAHR", "JAHR_ZIEL_PT", "JAHR_IST_PT", "JAHR_FC_PT", "JAHR_ABW_PT", "JAHR_QUOTE", "JAHR_BEDARF_PT_AT")
IST_FELDER = ("PT", "EUR", "KUM_PT", "KUM_EUR", "BUDGET_PT", "BUDGET_EUR")
MA_FELDER = ("NAME", "MA_ART", "DATENSTAND", "ANZ_VERTRAEGE_AKTIV", "IST_PT", "IST_EUR", "AUSLASTUNG_PCT", "FC_PT",
             "FC_EUR")
PROJEKT_FELDER = ("PROJEKTNAME", "VERANTWORTLICHER", "DATENSTAND", "BUDGET_EUR", "SUMME_VERTRAGSBUDGET_EUR",
                  "IST_EUR", "ANZ_VERTRAEGE", "FC_EUR", "MEHRKOSTEN_EUR")


def ma_monat(stamm, D, mas):
    """Ist- und Soll-Stunden je Mitarbeiter und Monat (12 Monate bis zur Periode von D), Phase 8c.
    IST_STD = Stunden der Monatswerte auf berechneten Vertraegen (ohne OFFEN/IGNORIEREN);
    SOLL_STD = Summe ueber aktive Zuordnungen mit Auslastung: Auslastung x Arbeitstage(Monat geschnitten mit
    Vertragslaufzeit und Zuordnung) x Std/PT (STD_JE_PT des Vertrags, sonst 8)."""
    vs, seen = [], set()
    for v in stamm["vertrag"]:
        if v.get("AKTIV") is not False and (v.get("STATUS") or "").upper() != "STORNIERT" and v["VERTRAG_ID"] not in seen:
            vs.append(v)
            seen.add(v["VERTRAG_ID"])
    vmap = {v["VERTRAG_ID"]: v for v in vs}
    pers = [per(D)]
    while len(pers) < 12:
        pers.insert(0, prev_per(pers[0]))
    out = {}
    for ma in mas:
        zs = [z for z in stamm["zuordnung"] if z["MA_ID"] == ma and active(z) and z["VERTRAG_ID"] in vmap]
        for q_ in pers:
            ist_std = sum(r["STUNDEN"] for r in stamm["monat"]
                          if r["MA_ID"] == ma and r["PERIODE"] == q_ and r["VERTRAG_ID"] in vmap)
            soll = 0.0
            for z in zs:
                v = vmap[z["VERTRAG_ID"]]
                if z.get("AUSLASTUNG_PCT") is None or not v["START"] or not v["ENDE"]:
                    continue
                von = max(m_start(q_), v["START"], z["GUELTIG_AB"] or m_start(q_))
                bis = min(m_end(q_), v["ENDE"], z["GUELTIG_BIS"] or m_end(q_))
                soll += z["AUSLASTUNG_PCT"] * at(von, bis) * (v.get("STD_JE_PT") or T.STD_JE_PT)
            out["%s|%d" % (ma, q_)] = {"IST_STD": ist_std, "SOLL_STD": soll}
    return out


MA_MONAT_FELDER = ("IST_STD", "SOLL_STD")

MA_JAHR_FELDER = ("JAHR", "STICHTAG", "ZIEL_PT", "IST_PT", "SOLL_BIS_PT", "ABW_SOLL_PT", "RATE_PT_AT", "RATE_4W_PT_AT",
                  "FC_PT", "FC_4W_PT", "QUOTE", "QUOTE_4W", "BEDARF_PT_AT", "OFFEN_PT", "AMPEL")


def bewerte_jz(q, sw):
    """Ampel einer Jahreszielquote: schlechteres Ergebnis von JAHRESZIEL_UNTER (<) und JAHRESZIEL_UEBER (>)"""
    if q is None:
        return "NA"
    best = "NA"
    rang = {"NA": 0, "GRUEN": 1, "GELB": 2, "ROT": 3}
    for ind in ("JAHRESZIEL_UNTER", "JAHRESZIEL_UEBER"):
        s = sw.get(ind)
        if not s or not s["AKTIV"]:
            continue
        lt = s["RICHTUNG"] == "<"
        hit = lambda g: g is not None and (q < g if lt else q > g)  # noqa: E731
        e = "ROT" if hit(s["ROT"]) else ("GELB" if hit(s["GELB"]) else "GRUEN")
        if rang[e] > rang[best]:
            best = e
    return best


MA_JAHR_MONAT_FELDER = ("IST_KUM", "FC_KUM", "FC4_KUM", "SOLL_KUM")
RANG = {"NA": 0, "GRUEN": 1, "GELB": 2, "ROT": 3}


def ma_jahr(stamm, S, sw, intern_personenbezug=True):
    """Jahresziele je Vertrag und Person (docs Kap. 13.12b), taeglich zum Stichtag S (letzter Buchungstag).
    Ziele: tbl_Jahresziel-Zeilen mit MA_ID fuer das Jahr y von S (erster Eintrag je Vertrag+Person gilt); Vertrag
    nicht storniert/inaktiv; Interne entfallen bei INTERN_PERSONENBEZUG = FALSCH.
    Zeitraum: max(01.01., Vertragsbeginn, Zuordnung ab, Eintritt) .. min(31.12., Vertragsende, Zuordnung bis, Austritt)
    (Zuordnung: aktive Zeilen von Vertrag+Person, fruehestes Ab / spaetestes Bis, leer = offen).
    IST_PT = PT der CATS-Einzelbuchungen der Person auf diesem Vertrag im Jahr bis S; Tempo Jahr = IST / AT(Beginn..S);
    Tempo 4 Wochen = Ist(S-27 .. S) / AT(max(Beginn, S-27) .. S); FC_PT / FC_4W_PT = IST + Tempo x AT(S+1 .. Ende);
    SOLL_BIS_PT = Ziel x AT(Beginn..S) / AT(Beginn..Ende); QUOTE/QUOTE_4W = FC / Ziel; BEDARF = (Ziel-IST)/AT(S+1..Ende);
    OFFEN_PT = offene (nicht zugeordnete) PT der Person im Jahr bis S (Hinweis); AMPEL = schlechteres Ergebnis der
    beiden Hochrechnungen nach JAHRESZIEL_UNTER/UEBER. Monatsverlauf in ma_jahr.monat ("VID|MA|PERIODE")."""
    y = S.year
    j0, j1 = dt.date(y, 1, 1), dt.date(y, 12, 31)
    mas = {m["MA_ID"]: m for m in stamm["mitarbeiter"]}
    vmap = {}
    for v in stamm["vertrag"]:
        if v.get("AKTIV") is not False and (v.get("STATUS") or "").upper() != "STORNIERT" and v["VERTRAG_ID"] not in vmap:
            vmap[v["VERTRAG_ID"]] = v
    einzel = stamm.get("cats_einzel", [])
    ma_jahr.monat = {}
    out = {}
    s1 = S + dt.timedelta(days=1)
    s28 = S - dt.timedelta(days=27)
    for z in stamm.get("jahresziel", []):
        vid, ma = z["VERTRAG_ID"], z.get("MA_ID")
        key = "%s|%s" % (vid, ma)
        if not ma or z["JAHR"] != y or key in out or vid not in vmap:
            continue
        m = mas.get(ma, {})
        if not intern_personenbezug and m.get("MA_ART") == "INTERN":
            continue
        v = vmap[vid]
        zs = [x for x in stamm["zuordnung"] if x["VERTRAG_ID"] == vid and x["MA_ID"] == ma and x.get("AKTIV") is not False]
        ab = min((x["GUELTIG_AB"] or j0 for x in zs), default=j0)
        zb = max((x["GUELTIG_BIS"] or j1 for x in zs), default=j1)
        von = max(j0, v["START"] or j0, ab, m.get("EINTRITT") or j0)
        bis = min(j1, v["ENDE"] or j1, zb, m.get("AUSTRITT") or j1)
        mine = [r for r in einzel if r["MA_ID"] == ma and r["VERTRAG_ID"] == vid and j0 <= r["DATUM"] <= S]
        ist = sum(r["PT"] for r in mine)
        ist4 = sum(r["PT"] for r in mine if r["DATUM"] >= s28)
        offen = sum(r["PT"] for r in einzel if r["MA_ID"] == ma and r["VERTRAG_ID"].startswith("OFFEN")
                    and j0 <= r["DATUM"] <= S)
        at_b = at(von, S) if S >= von else 0.0
        r0 = max(s1, von)
        at_r = at(r0, bis) if bis >= r0 else 0.0
        at_g = at(von, bis) if bis >= von else 0.0
        v4 = max(von, s28)
        at_4 = at(v4, S) if S >= v4 else 0.0
        rate = ist / at_b if at_b else None
        rate4 = ist4 / at_4 if at_4 else None
        fc = ist + (rate or 0.0) * at_r
        fc4 = ist + (rate4 or 0.0) * at_r
        ziel = z["ZIEL_PT"]
        soll = ziel * at_b / at_g if at_g else None
        q, q4 = div(fc, ziel), div(fc4, ziel)
        a1, a2 = bewerte_jz(q, sw), bewerte_jz(q4, sw)
        for mo in range(1, 13):
            m0 = dt.date(y, mo, 1)
            me = (dt.date(y + (mo == 12), mo % 12 + 1, 1) - dt.timedelta(days=1))
            ik = sum(r["PT"] for r in mine if r["DATUM"] <= me) if m0 <= S else None
            b = min(me, bis)
            rest = (at(r0, b) if b >= r0 else 0.0) if me >= S else None
            fk = ist + (rate or 0.0) * rest if rest is not None else None
            f4 = ist + (rate4 or 0.0) * rest if rest is not None else None
            sk = ziel * (at(von, b) if b >= von else 0.0) / at_g if at_g else None
            ma_jahr.monat["%s|%d" % (key, y * 100 + mo)] = {"IST_KUM": ik, "FC_KUM": fk, "FC4_KUM": f4, "SOLL_KUM": sk}
        out[key] = {"JAHR": y, "STICHTAG": S, "ZIEL_PT": ziel, "IST_PT": ist, "SOLL_BIS_PT": soll,
                    "ABW_SOLL_PT": ist - soll if soll is not None else None, "RATE_PT_AT": rate, "RATE_4W_PT_AT": rate4,
                    "FC_PT": fc, "FC_4W_PT": fc4, "QUOTE": q, "QUOTE_4W": q4,
                    "BEDARF_PT_AT": (ziel - ist) / at_r if at_r else None, "OFFEN_PT": offen,
                    "AMPEL": a1 if RANG[a1] >= RANG[a2] else a2}
    return out


def schwellen_jz():
    """Schwellen JAHRESZIEL_UNTER/UEBER (allgemeine Zeile) aus schema/seeds/schwellwerte.csv"""
    res = {}
    for line in open(os.path.join(ROOT, "schema", "seeds", "schwellwerte.csv"), encoding="utf-8"):
        f = line.rstrip("\n").split(";")
        if f[0] in ("JAHRESZIEL_UNTER", "JAHRESZIEL_UEBER") and f[1] == "":
            num = lambda v: float(v) if v.strip() else None  # noqa: E731
            res[f[0]] = {"AKTIV": f[2] == "TRUE", "GELB": num(f[3]), "ROT": num(f[4]), "RICHTUNG": f[5]}
    return res


def build():
    out = ["ART;VARIANTE;SCHLUESSEL;FELD;WERT"]
    for i, (man, bis, heute, exp) in enumerate(T.DATENSTAND_FAELLE, 1):
        d = datenstand(man, bis, heute)
        assert d == exp, (i, d, exp)
        out.append("DATENSTAND;;%d;D;%s" % (i, fmt(d)))
    for var, saison in (("STANDARD", {}), ("SAISON", T.SAISON)):
        res, ist, fc, mas, prs = calc_all(T.STAMM, T.DATENSTAND, saison)
        mm = ma_monat(T.STAMM, T.DATENSTAND, mas)
        jr = calc_all.jahr
        mj = ma_jahr(T.STAMM, T.MA_STICHTAG, schwellen_jz())
        mjm = ma_jahr.monat
        for name, d in (("VERTRAG", res), ("IST", ist), ("FC", fc), ("MA", mas), ("PROJEKT", prs), ("MA_MONAT", mm),
                        ("JAHR", jr), ("MA_JAHR", mj), ("MA_JAHR_MONAT", mjm)):
            out.append("COUNT;%s;%s;;%d" % (var, name, len(d)))
        for k in sorted(res):
            for f in VERTRAG_FELDER:
                out.append("VERTRAG;%s;%s;%s;%s" % (var, k, f, q(fmt(res[k].get(f)))))
        for k in sorted(ist):
            for f in IST_FELDER:
                out.append("IST;%s;%s;%s;%s" % (var, k, f, fmt(ist[k][f])))
        for k in sorted(fc):
            for f in IST_FELDER:
                out.append("FC;%s;%s;%s;%s" % (var, k, f, fmt(fc[k][f])))
        for k in sorted(mas):
            for f in MA_FELDER:
                out.append("MA;%s;%s;%s;%s" % (var, k, f, q(fmt(mas[k][f]))))
        for k in sorted(prs):
            for f in PROJEKT_FELDER:
                out.append("PROJEKT;%s;%s;%s;%s" % (var, k, f, q(fmt(prs[k][f]))))
        for k in sorted(mm):
            for f in MA_MONAT_FELDER:
                out.append("MA_MONAT;%s;%s;%s;%s" % (var, k, f, fmt(mm[k][f])))
        for k in sorted(jr):
            for f in JAHR_FELDER:
                out.append("JAHR;%s;%s;%s;%s" % (var, k, f, q(fmt(jr[k][f]))))
        for k in sorted(mj):
            for f in MA_JAHR_FELDER:
                out.append("MA_JAHR;%s;%s;%s;%s" % (var, k, f, q(fmt(mj[k][f]))))
        for k in sorted(mjm):
            for f in MA_JAHR_MONAT_FELDER:
                out.append("MA_JAHR_MONAT;%s;%s;%s;%s" % (var, k, f, fmt(mjm[k][f])))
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
