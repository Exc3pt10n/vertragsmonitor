"""Referenz fuer das Management-Dashboard (Spezifikation fuer die Formeln von modDashboard, docs Kap. 16.3/16.9).

Eingaben: Szenarien aus tools/testdata_calc.py, Kennzahlen aus reference_calc, Ampeln aus reference_ampel (STANDARD),
Snapshots = testdata SNAPSHOT ohne Zeilen des Datenstands D + Snapshot der aktuellen Berechnung (wie WriteSnapshot).
Erzeugt tests/golden/dashboard.csv, Format ART;VARIANTE;SCHLUESSEL;FELD;WERT:
  KPI;<Var>;<Name>;;<Wert>
  TOP_RISIKO|TOP_DELTA|TOP_KOSTEN;<Var>;<Rang>;VERTRAG_ID;<id>   (COUNT_... = Anzahl Zeilen)
  CHART_ART;<Var>;<Vertragsart>;ROT|GELB|GRAU|GRUEN;<Anzahl>
  CHART_PROJ;<Var>;<Projekt>;BUDGET|FC;<EUR>
  VERLAUF;ALLE;<Datenstand>;FC|BUDGET;<EUR>
Phase 8b (Auswahl je Dashboard, Kennzahlen und Diagrammdaten):
  DBV_KPI;<VERTRAG_ID>;<Feld>;;<Wert>       DB_Vertrag (Kacheln aus tbl_Kennzahl)
  DBV_BURN;<VERTRAG_ID>;<Monatsende>;ISTKUM|FCKUM|MIN|MAX|SOLL;<PT> (leer = #NV, nicht gezeichnet)
  DBV_SNAP;<VERTRAG_ID>;<Datenstand>;FC|BUDGET;<PT>;  DBV_COUNT;<VERTRAG_ID>;BURN|AMPEL|KOND|SNAP;;<n>
  DBP_KPI;<PROJEKT_ID>;<Name>;;<Wert>        DB_Projekt (Kopf, Budgetuebersicht)
  DBP_VERTRAG;<PROJEKT_ID>;<Rang>;VERTRAG_ID;<id>   DBP_VERLAUF;<PROJEKT_ID>;<Monatsende>;ISTKUM|FCKUM;<EUR>
Phase 8c (DB_Mitarbeiter):
  DBM_KPI;<MA_ID>;<Feld>;;<Wert>   DBM_VERTRAG;<MA_ID>;<Rang>;VERTRAG_ID;<id>   DBM_MONAT;<MA_ID>;<Monatsende>;IST|SOLL
  DBM_COUNT;<MA_ID>;VERTRAG|GANTT|MONAT;;<n>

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
DB_Vertrag: Burn-up aus tbl_Forecast_Monat (IST- und FC-Zeilen des Vertrags nach Periode, x = Monatsende):
  ISTKUM = KUM_PT der IST-Zeilen; FCKUM = KUM_PT der FC-Zeilen und der letzten IST-Zeile (Anschluss);
  MIN/MAX (Korridor) nur dort: i + (KUM_PT - i) x (FC_PT_MIN bzw. FC_PT_MAX - i) / (FC_PT_ENDE - i), i = IST_PT,
  bei FC_PT_ENDE = i der KUM_PT; SOLL = BUDGET_PT x Anteil Kalendertage Start..min(Monatsende, Ende) an der
  Laufzeit (0..1), leer ohne Budget. Prognoseverlauf: Snapshots des Vertrags nach Datenstand (FC_PT_ENDE, BUDGET_PT).
DB_Projekt: Budgetbasis B = Projektbudget, sonst Summe Vertragsbudgets; FCREST = FC - IST, REST = max(0, B - FC),
  UEBER = max(0, FC - B), ABDECKUNG = Summe Vertragsbudgets / Projektbudget. Vertragsliste nach RISIKO_SCORE
  absteigend, dann VERTRAG_ID. Verlauf: je Periode der Projektvertraege Summe EUR (leer = 0), kumuliert;
  ISTKUM nur IST-Zeilen bis zur Periode von D, FCKUM (IST + FC) ab der Periode von D.
DB_Mitarbeiter: Zuordnungen des Mitarbeiters (AKTIV nicht FALSCH), Zeitraum = GUELTIG_AB/BIS, sonst Vertragsbeginn/-ende;
  nach Beginn absteigend, dann VERTRAG_ID, hoechstens 12. Zeitleiste: 11 Monate (Monat von D -5 .. +5), Zelle = 1,
  wenn der Zeitraum den Monat beruehrt (GANTT = Anzahl Einsen). EINSATZDAUER = groesster Messwert des Indikators
  EINSATZDAUER der zugeordneten Vertraege (leer, wenn keiner). Monatsdaten aus tbl_MA_Monat (reference_calc.ma_monat).
"""
import datetime as dt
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
    ("VERANTW_DREI", None, None, "Frau Drei"),
]


def n(x):
    return x if x is not None else 0.0


def calc(art, lief, verantw):
    D = T.DATENSTAND
    res, _, _, mas, prs = C.calc_all(T.STAMM, D, {})
    adet, vout, maout, _ = A.calc(T.STAMM, D, True)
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
                and (verantw is None or verantw_eff(r) == verantw))

    def verantw_eff(r):
        """Vertragsverantwortlicher, sonst Verantwortlicher des Projekts"""
        v = (vmap[r["VERTRAG_ID"]].get("VERTRAGSVERANTW") or "").strip()
        return v if v else (pver.get(r.get("PROJEKT_ID")) or "").strip()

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

    # Jahresziele je Vertrag und Person ueber die gefilterten Vertraege (Kap. 13.12b)
    ids = {r["VERTRAG_ID"] for r in M}
    mj = [o for k_, o in C.ma_jahr(T.STAMM, T.MA_STICHTAG, C.schwellen_jz()).items() if k_.split("|")[0] in ids]
    kpi["JZ_ZIEL"] = sum(o["ZIEL_PT"] for o in mj)
    kpi["JZ_FC"] = sum(o["FC_PT"] for o in mj)
    kpi["JZ_QUOTE"] = kpi["JZ_FC"] / kpi["JZ_ZIEL"] if kpi["JZ_ZIEL"] else None
    kpi["JZ_UNTER"] = sum(1 for o in mj if o["AMPEL"] in ("GELB", "ROT") and o["QUOTE"] is not None and o["QUOTE"] < 1)
    kpi["JZ_UEBER"] = sum(1 for o in mj if o["AMPEL"] in ("GELB", "ROT") and o["QUOTE"] is not None and o["QUOTE"] > 1)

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
    out += build_8b()
    return "\n".join(out) + "\n"


def monatsende(p):
    y, m = divmod(p, 100)
    return (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


def dbv(vid, res, ist, fc, vout, detail):
    k = res[vid]
    out = []
    for f in ("IST_PT", "BUDGET_PT", "VERBRAUCH_PT_PCT", "IST_EUR", "BUDGET_EUR", "VERBRAUCH_EUR_PCT", "ZEIT_PCT",
              "BURN_INDEX", "REST_PT", "REST_EUR", "FC_PT_ENDE", "FC_EUR_ENDE", "FC_METHODE", "RATE_FC",
              "REICHWEITE_DATUM", "ENTSCHEIDUNG_BIS"):
        out.append("DBV_KPI;%s;%s;;%s" % (vid, f, C.fmt(k.get(f))))
    out.append("DBV_KPI;%s;AMPEL;;%s" % (vid, vout[vid]["AMPEL"]))
    rows = sorted([(int(key.split("|")[1]), "IST", r) for key, r in ist.items() if key.split("|")[0] == vid] +
                  [(int(key.split("|")[1]), "FC", r) for key, r in fc.items() if key.split("|")[0] == vid])
    last_ist = max([p for p, t, _ in rows if t == "IST"], default=None)
    i, fe = k.get("IST_PT"), k.get("FC_PT_ENDE")
    out.append("DBV_COUNT;%s;BURN;;%d" % (vid, len(rows)))
    for p, t, r in rows:
        me = monatsende(p)
        kum = r["KUM_PT"]
        vals = {"ISTKUM": kum if t == "IST" else None}
        anschluss = t == "FC" or p == last_ist
        vals["FCKUM"] = kum if anschluss else None
        for name, grenze in (("MIN", k.get("FC_PT_MIN")), ("MAX", k.get("FC_PT_MAX"))):
            if not anschluss or fe is None or grenze is None:
                vals[name] = None
            elif fe == i:
                vals[name] = kum
            else:
                vals[name] = i + (kum - i) * (grenze - i) / (fe - i)
        S, E, b = k.get("START"), k.get("ENDE"), k.get("BUDGET_PT")
        if b is None or S is None or E is None:
            vals["SOLL"] = None
        else:
            anteil = ((min(me, E) - S).days + 1) / ((E - S).days + 1)
            vals["SOLL"] = b * min(1.0, max(0.0, anteil))
        for f in ("ISTKUM", "FCKUM", "MIN", "MAX", "SOLL"):
            out.append("DBV_BURN;%s;%s;%s;%s" % (vid, me.isoformat(), f, C.fmt(vals[f])))
    out.append("DBV_COUNT;%s;AMPEL;;%d" % (vid, sum(1 for x in detail if x.startswith(vid + "|"))))
    out.append("DBV_COUNT;%s;KOND;;%d" % (vid, sum(1 for x in T.STAMM["kondition"] if x["VERTRAG_ID"] == vid)))
    # Jahresziele des Vertrags = Summe ueber seine Personen (tbl_MA_Jahr, Kap. 13.12b)
    mj = C.ma_jahr(T.STAMM, T.MA_STICHTAG, C.schwellen_jz())
    keys = sorted(k_ for k_ in mj if k_.split("|")[0] == vid)
    rows_mj = [mj[k_] for k_ in keys]

    def summe(f):
        return sum(n(o.get(f)) for o in rows_mj) if rows_mj else None
    for f, k_ in (("MJ_ZIEL", "ZIEL_PT"), ("MJ_FC", "FC_PT"), ("MJ_IST", "IST_PT"), ("MJ_SOLL", "SOLL_BIS_PT"),
                  ("MJ_ABW", "ABW_SOLL_PT"), ("MJ_BEDARF", "BEDARF_PT_AT"), ("MJ_FC4", "FC_4W_PT"), ("MJ_OFFEN", "OFFEN_PT")):
        out.append("DBV_KPI;%s;%s;;%s" % (vid, f, C.fmt(summe(k_))))
    out.append("DBV_COUNT;%s;MJ;;%d" % (vid, min(6, len(rows_mj))))
    if rows_mj:
        y = max(o["JAHR"] for o in rows_mj)
        S_ = max(o["STICHTAG"] for o in rows_mj)
        ps = S_.year * 100 + S_.month
        for mo in range(1, 13):
            p = y * 100 + mo
            ms = [C.ma_jahr.monat["%s|%d" % (k_, p)] for k_ in keys]
            vals = {"ISTKUM": None if p > ps else sum(n(x["IST_KUM"]) for x in ms),
                    "FCKUM": None if p < ps else sum(n(x["FC_KUM"]) for x in ms),
                    "FC4KUM": None if p < ps else sum(n(x["FC4_KUM"]) for x in ms),
                    "ZIEL": summe("ZIEL_PT"), "SOLL": sum(n(x["SOLL_KUM"]) for x in ms)}
            for f in ("ISTKUM", "FCKUM", "FC4KUM", "ZIEL", "SOLL"):
                out.append("DBV_JAHR;%s;%s;%s;%s" % (vid, monatsende(p).isoformat(), f, C.fmt(vals[f])))
    out.append("DBV_COUNT;%s;JAHR;;%d" % (vid, min(8, sum(1 for x in C.calc_all.jahr if x.split("|")[0] == vid))))
    D = T.DATENSTAND
    snaps = [s for s in T.STAMM["snapshot"] if s["DATENSTAND"] != D and s["VERTRAG_ID"] == vid]
    snaps.append({"DATENSTAND": D, "FC_PT_ENDE": k.get("FC_PT_ENDE"), "BUDGET_PT": k.get("BUDGET_PT")})
    snaps.sort(key=lambda s: s["DATENSTAND"])
    out.append("DBV_COUNT;%s;SNAP;;%d" % (vid, len(snaps)))
    for s_ in snaps:
        out.append("DBV_SNAP;%s;%s;FC;%s" % (vid, s_["DATENSTAND"].isoformat(), C.fmt(n(s_.get("FC_PT_ENDE")))))
        out.append("DBV_SNAP;%s;%s;BUDGET;%s" % (vid, s_["DATENSTAND"].isoformat(), C.fmt(n(s_.get("BUDGET_PT")))))
    return out


def dbp(pid, res, ist, fc, vout, prs):
    p = prs[pid]
    out = []
    b = p["BUDGET_EUR"] if p.get("BUDGET_EUR") is not None else p["SUMME_VERTRAGSBUDGET_EUR"]
    kpi = {"IST_EUR": p["IST_EUR"], "FC_EUR": p["FC_EUR"], "SUMME_VERTRAGSBUDGET_EUR": p["SUMME_VERTRAGSBUDGET_EUR"],
           "MEHRKOSTEN_EUR": p["MEHRKOSTEN_EUR"], "ANZ_VERTRAEGE": p["ANZ_VERTRAEGE"],
           "ABDECKUNG": p["SUMME_VERTRAGSBUDGET_EUR"] / p["BUDGET_EUR"] if p.get("BUDGET_EUR") else None,
           "FCREST": p["FC_EUR"] - p["IST_EUR"], "REST": max(0.0, b - p["FC_EUR"]), "UEBER": max(0.0, p["FC_EUR"] - b)}
    for f in kpi:
        out.append("DBP_KPI;%s;%s;;%s" % (pid, f, C.fmt(kpi[f])))
    mine = [vid for vid in res if res[vid].get("PROJEKT_ID") == pid]
    for i, vid in enumerate(sorted(mine, key=lambda v: (-vout[v]["RISIKO_SCORE"], v)), 1):
        out.append("DBP_VERTRAG;%s;%d;VERTRAG_ID;%s" % (pid, i, vid))
    out.append("DBP_COUNT;%s;VERTRAG;;%d" % (pid, len(mine)))
    rows = [(int(key.split("|")[1]), "IST", r) for key, r in ist.items() if key.split("|")[0] in mine] + \
           [(int(key.split("|")[1]), "FC", r) for key, r in fc.items() if key.split("|")[0] in mine]
    pd = C.per(T.DATENSTAND)
    pers = sorted({x[0] for x in rows})
    ci = ca = 0.0
    out.append("DBP_COUNT;%s;VERLAUF;;%d" % (pid, len(pers)))
    for q in pers:
        ci += sum(n(r["EUR"]) for p_, t, r in rows if p_ == q and t == "IST")
        ca += sum(n(r["EUR"]) for p_, t, r in rows if p_ == q)
        me = monatsende(q).isoformat()
        out.append("DBP_VERLAUF;%s;%s;ISTKUM;%s" % (pid, me, C.fmt(ci if q <= pd else None)))
        out.append("DBP_VERLAUF;%s;%s;FCKUM;%s" % (pid, me, C.fmt(ca if q >= pd else None)))
    return out


def build_8b():
    res, ist, fc, mas, prs = C.calc_all(T.STAMM, T.DATENSTAND, {})
    detail, vout, _, _ = A.calc(T.STAMM, T.DATENSTAND, True)
    out = []
    for vid in DBV_VERTRAEGE:
        out += dbv(vid, res, ist, fc, vout, detail)
    for pid in DBP_PROJEKTE:
        out += dbp(pid, res, ist, fc, vout, prs)
    for ma in DBM_MITARBEITER:
        out += dbm(ma, mas, detail)
    return out


def dbm(ma, mas, detail):
    D = T.DATENSTAND
    o = mas[ma]
    out = []
    zs = [z for z in T.STAMM["zuordnung"] if z["MA_ID"] == ma and z.get("AKTIV") is not False]
    vmap = {v["VERTRAG_ID"]: v for v in T.STAMM["vertrag"]}
    rows = []
    for z in zs:
        v = vmap.get(z["VERTRAG_ID"], {})
        rows.append((z.get("GUELTIG_AB") or v.get("START"), z.get("GUELTIG_BIS") or v.get("ENDE"), z["VERTRAG_ID"]))
    rows.sort(key=lambda r: r[2])
    rows.sort(key=lambda r: r[0] or dt.date(1900, 1, 1), reverse=True)
    rows = rows[:12]
    ed = [detail["%s|EINSATZDAUER" % vid]["MESSWERT"] for vid in {z["VERTRAG_ID"] for z in zs}
          if "%s|EINSATZDAUER" % vid in detail and detail["%s|EINSATZDAUER" % vid]["MESSWERT"] is not None]
    m = {x["MA_ID"]: x for x in T.STAMM["mitarbeiter"]}.get(ma, {})
    kpi = {"NAME": o["NAME"], "MA_ART": m.get("MA_ART"), "ANZ_VERTRAEGE_AKTIV": o["ANZ_VERTRAEGE_AKTIV"],
           "IST_PT": o["IST_PT"], "FC_PT": o["FC_PT"], "AUSLASTUNG_PCT": o["AUSLASTUNG_PCT"],
           "EINSATZDAUER": max(ed) if ed else None}
    mj = [o for k_, o in C.ma_jahr(T.STAMM, T.MA_STICHTAG, C.schwellen_jz()).items() if k_.split("|")[1] == ma]
    for f, k in (("MJ_ZIEL", "ZIEL_PT"), ("MJ_IST", "IST_PT"), ("MJ_FC", "FC_PT")):
        kpi[f] = sum(o[k] for o in mj) if mj else None
    kpi["MJ_QUOTE"] = kpi["MJ_FC"] / kpi["MJ_ZIEL"] if mj and kpi["MJ_ZIEL"] else None
    for f in kpi:
        out.append("DBM_KPI;%s;%s;;%s" % (ma, f, C.fmt(kpi[f])))
    out.append("DBM_COUNT;%s;VERTRAG;;%d" % (ma, len(rows)))
    for i, r in enumerate(rows, 1):
        out.append("DBM_VERTRAG;%s;%d;VERTRAG_ID;%s" % (ma, i, r[2]))
    p0 = C.per(D)
    pers = [p0]
    for _ in range(5):
        pers.insert(0, C.prev_per(pers[0]))
    for _ in range(5):
        p_ = pers[-1]
        pers.append(p_ + 1 if p_ % 100 < 12 else (p_ // 100 + 1) * 100 + 1)
    g = 0
    for a, b, _ in rows:
        a = a or dt.date(1900, 1, 1)
        b = b or dt.date(9999, 12, 31)
        g += sum(1 for p_ in pers if a <= C.m_end(p_) and b >= C.m_start(p_))
    out.append("DBM_COUNT;%s;GANTT;;%d" % (ma, g))
    mm = C.ma_monat(T.STAMM, D, mas)
    keys = sorted(k for k in mm if k.split("|")[0] == ma)
    out.append("DBM_COUNT;%s;MONAT;;%d" % (ma, len(keys)))
    for k in keys:
        me = monatsende(int(k.split("|")[1])).isoformat()
        out.append("DBM_MONAT;%s;%s;IST;%s" % (ma, me, C.fmt(mm[k]["IST_STD"])))
        out.append("DBM_MONAT;%s;%s;SOLL;%s" % (ma, me, C.fmt(mm[k]["SOLL_STD"])))
    return out


DBV_VERTRAEGE = ("C01", "C06", "C07", "C22")
DBM_MITARBEITER = ("M1", "M3", "M5")
DBP_PROJEKTE = ("PRJ1", "PRJ2")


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
