"""Referenzimplementierung der Ampellogik (Spezifikation fuer modAmpel, docs Kap. 14), Phase 7a.

Eingaben: Szenarien aus tools/testdata_calc.py (Kennzahlen/Forecast aus reference_calc.calc_all, Variante STANDARD),
Schwellen aus schema/seeds/schwellwerte.csv. Erzeugt tests/golden/ampel.csv, Format ART;VARIANTE;SCHLUESSEL;FELD;WERT:
  DETAIL;<Var>;<VERTRAG_ID>|<INDIKATOR>;ERGEBNIS|MESSWERT;<Wert>
  VERTRAG;<Var>;<VERTRAG_ID>;AMPEL|AMPEL_WERT|GRUENDE|EXPOSURE_EUR|RISIKO_SCORE;<Wert>
  MA;<Var>;<MA_ID>;AMPEL|AMPEL_WERT|GRUENDE|ANZ_KRITISCH;<Wert>
  PROJEKT;<Var>;<PROJEKT_ID>;AMPEL|AMPEL_WERT|GRUENDE|ANZ_ROT|ANZ_GELB|ANZ_GRAU|EXPOSURE_EUR;<Wert>
GRUENDE = Indikatorcodes der gelben/roten Indikatoren (rot zuerst, sonst in Reihenfolge der Schwellwerttabelle),
mit "|" getrennt; DATENQUALITAET am Ende, wenn grau. Die Begruendungstexte selbst erzeugt VBA aus texte.csv.
Varianten: STANDARD, INTERN_AUS (INTERN_PERSONENBEZUG = FALSCH).

Regeln:
  - Bezugstag aller Tagesangaben ist der Datenstand D (reproduzierbar).
  - Schwelle je Indikator: Zeile mit GILT_FUER_ART = Vertragsart, sonst die allgemeine (leer). AKTIV = FALSCH
    -> Indikator NA. Bewertung: ROT, wenn ROT_AB gesetzt und "Messwert RICHTUNG ROT_AB"; sonst GELB analog; sonst
    GRUEN. Messwert leer -> NA.
  - Anwendbarkeit: Status AKTIV -> alle Indikatoren; ENTWURF -> nur LAUFZEIT und ENTSCHEIDUNG; sonst keiner.
  - Messwerte: LAUFZEIT = REST_KT; ENTSCHEIDUNG = ENTSCHEIDUNG_BIS - D (nur VERL_BEDARF <> NEIN);
    BUDGET_PT/EUR = Verbrauchsquote; REST_PT; BURN_INDEX (leer unter BURN_MIN_ZEIT_PCT);
    FORECAST = max(FC_PT_ENDE/BUDGET_PT, FC_EUR_ENDE/BUDGET_EUR), ROT zusaetzlich bei FC_PT_ENDE > MAX_PT oder
    FC_EUR_ENDE > MAX_EUR; REICHWEITE = REICHWEITE_DATUM - D, nur wenn REICHWEITE_DATUM < ENDE;
    UNTERAUSSCHOEPFUNG = FC_PT_ENDE/BUDGET_PT ab ZEIT_PCT >= UNTERAUSSCH_MIN_ZEIT_PCT;
    JAHRESZIEL_UEBER/UNTER = JAHR_QUOTE (Forecast zum 31.12. / Jahresziel des Jahres von D, leer ohne Ziel); NACH_ENDE = Stunden in
    Monaten nach dem Monat des Vertragsendes (bis D); KONDITION = |BUDGET_PT * Tagessatz am Start - BUDGET_EUR|
    / BUDGET_EUR; EINSATZDAUER = Monate (Tage/30,4375) vom Start des aeltesten Vorgaengers bis min(D, Ende), mindestens 0.
  - DATENQUALITAET (GRAU): kein Tagessatz; keine aktive Zuordnung; keine Buchung im Monat von D, obwohl am D
    eine aktive Zuordnung eines CATS-relevanten MA besteht und der Vertrag laeuft; offene Stunden (OFFEN) der
    aktiv zugeordneten MA im Vertragszeitraum bis D > GELB_AB (8 h). Messwert = Anzahl erfuellter Bedingungen.
  - Gesamtampel: ROT > GELB > GRUEN; GRAU ueberschreibt nur GRUEN; ohne bewertete Indikatoren NA.
    AMPEL_WERT: ROT 3, GELB 2, GRAU 1, GRUEN 0, NA 0.
  - EXPOSURE_EUR = MEHRKOSTEN_EUR (leer -> 0) + AVG_EUR_MONAT, wenn ENTSCHEIDUNG rot und VERL_BEDARF = JA.
    RISIKO_SCORE = AMPEL_WERT * 1.000.000 + EXPOSURE_EUR.
  - Mitarbeiter: schlechteste Ampel der Vertraege mit aktiver Zuordnung am D (Vertrag laeuft am D) und Indikator
    UEBERBUCHUNG (Summe Auslastung dieser Zuordnungen); ANZ_KRITISCH = Anzahl roter Vertraege. Interne bei
    INTERN_PERSONENBEZUG = FALSCH: AMPEL leer (keine personenbezogene Bewertung).
  - Projekt: schlechteste Vertragsampel und PROJEKTBUDGET = Summe FC_EUR / Projektbudget; Zaehler rot/gelb/grau;
    EXPOSURE_EUR = Summe.
"""
import csv
import datetime as dt
import io
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_calc as C  # noqa: E402
import testdata_calc as T  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "ampel.csv")
ORDER = ("LAUFZEIT", "ENTSCHEIDUNG", "BUDGET_PT", "BUDGET_EUR", "REST_PT", "BURN_INDEX", "FORECAST", "REICHWEITE",
         "UNTERAUSSCHOEPFUNG", "JAHRESZIEL_UEBER", "JAHRESZIEL_UNTER", "NACH_ENDE", "DATENQUALITAET", "EINSATZDAUER", "KONDITION")
WERT = {"ROT": 3, "GELB": 2, "GRAU": 1, "GRUEN": 0, "NA": 0}
UNTERAUSSCH_MIN_ZEIT_PCT = 0.25


def load_schwellen():
    text = open(os.path.join(ROOT, "schema", "seeds", "schwellwerte.csv"), encoding="utf-8").read()
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    rows = list(csv.DictReader(io.StringIO("\n".join(lines)), delimiter=";"))
    res = {}
    for r in rows:
        num = lambda v: float(v) if v.strip() else None  # noqa: E731
        res[(r["INDIKATOR"], r["GILT_FUER_ART"])] = {"AKTIV": r["AKTIV"] == "TRUE", "GELB": num(r["GELB_AB"]),
                                                     "ROT": num(r["ROT_AB"]), "RICHTUNG": r["RICHTUNG"]}
    return res


def schwelle(sw, ind, art):
    return sw.get((ind, art or "")) or sw.get((ind, ""))


def cmp(m, richtung, s):
    return {">=": m >= s, "<=": m <= s, ">": m > s, "<": m < s}[richtung]


def bewerte(m, s):
    if s is None or not s["AKTIV"]:
        return "NA"
    if m is None:
        return "NA"
    if s["ROT"] is not None and cmp(m, s["RICHTUNG"], s["ROT"]):
        return "ROT"
    if s["GELB"] is not None and cmp(m, s["RICHTUNG"], s["GELB"]):
        return "GELB"
    return "GRUEN"


def div(a, b):
    return a / b if a is not None and b else None


def gesamt(results):
    """results: [(Code, Ergebnis)] in ORDER -> (Ampel, Gruende)"""
    farben = [e for _, e in results]
    rot = [c for c, e in results if e == "ROT"]
    gelb = [c for c, e in results if e == "GELB"]
    grau = any(e == "GRAU" for e in farben)
    if rot:
        amp = "ROT"
    elif gelb:
        amp = "GELB"
    elif grau:
        amp = "GRAU"
    elif any(e == "GRUEN" for e in farben):
        amp = "GRUEN"
    else:
        amp = "NA"
    gruende = rot + gelb + (["DATENQUALITAET"] if grau else [])
    return amp, gruende


def vertrag_ampel(v, k, stamm, sw, D):
    art, status = v.get("VERTRAGSART"), (v.get("STATUS") or "").upper()
    if status == "AKTIV":
        anwendbar = set(ORDER)
    elif status == "ENTWURF":
        anwendbar = {"LAUFZEIT", "ENTSCHEIDUNG"}
    else:
        anwendbar = set()
    vid = v["VERTRAG_ID"]
    S, E = v["START"], v["ENDE"]
    m = {}
    m["LAUFZEIT"] = k["REST_KT"]
    m["ENTSCHEIDUNG"] = (k["ENTSCHEIDUNG_BIS"] - D).days \
        if k["ENTSCHEIDUNG_BIS"] is not None and (v.get("VERL_BEDARF") or "UNKLAR") != "NEIN" else None
    m["BUDGET_PT"] = k["VERBRAUCH_PT_PCT"]
    m["BUDGET_EUR"] = k["VERBRAUCH_EUR_PCT"]
    m["REST_PT"] = k["REST_PT"]
    m["BURN_INDEX"] = k["BURN_INDEX"]
    q = [x for x in (div(k["FC_PT_ENDE"], v["BUDGET_PT"]), div(k["FC_EUR_ENDE"], v["BUDGET_EUR"])) if x is not None]
    m["FORECAST"] = max(q) if q else None
    m["REICHWEITE"] = (k["REICHWEITE_DATUM"] - D).days \
        if k["REICHWEITE_DATUM"] is not None and E is not None and k["REICHWEITE_DATUM"] < E else None
    m["UNTERAUSSCHOEPFUNG"] = div(k["FC_PT_ENDE"], v["BUDGET_PT"]) \
        if k["ZEIT_PCT"] is not None and k["ZEIT_PCT"] >= UNTERAUSSCH_MIN_ZEIT_PCT else None
    m["JAHRESZIEL_UEBER"] = m["JAHRESZIEL_UNTER"] = k.get("JAHR_QUOTE")
    if E is not None:
        pe, pd = C.per(E), C.per(D)
        m["NACH_ENDE"] = sum(r.get("STUNDEN", 0.0) for r in stamm["monat"]
                             if r["VERTRAG_ID"] == vid and pe < r["PERIODE"] <= pd)
    else:
        m["NACH_ENDE"] = None
    konds = [x for x in stamm["kondition"] if x["VERTRAG_ID"] == vid]
    satz = C.satz_am(konds, S) if S is not None else None
    m["KONDITION"] = abs(v["BUDGET_PT"] * satz - v["BUDGET_EUR"]) / v["BUDGET_EUR"] \
        if satz is not None and v["BUDGET_PT"] is not None and v["BUDGET_EUR"] else None
    # Einsatzdauer ueber die Vorgaengerkette
    vmap = {x["VERTRAG_ID"]: x for x in stamm["vertrag"]}
    start, cur, seen = S, v, set()
    while cur.get("VORGAENGER_ID") and cur["VORGAENGER_ID"] in vmap and cur["VORGAENGER_ID"] not in seen:
        seen.add(cur["VORGAENGER_ID"])
        cur = vmap[cur["VORGAENGER_ID"]]
        if cur["START"] is not None and (start is None or cur["START"] < start):
            start = cur["START"]
    m["EINSATZDAUER"] = max(0.0, ((min(D, E) - start).days + 1) / 30.4375) if start is not None and E is not None else None
    # Datenqualitaet
    akt = [z for z in stamm["zuordnung"] if z["VERTRAG_ID"] == vid and z.get("AKTIV") is not False]
    names = {x["MA_ID"]: x for x in stamm["mitarbeiter"]}
    dq = 0
    if not konds:
        dq += 1
    if not akt:
        dq += 1
    if S is not None and E is not None and S <= D <= E:
        am_d = [z for z in akt if (z["GUELTIG_AB"] or D) <= D <= (z["GUELTIG_BIS"] or D)
                and names.get(z["MA_ID"], {}).get("CATS_RELEVANT")]
        if am_d and not any(r["VERTRAG_ID"] == vid and r["PERIODE"] == C.per(D) and r["PT"] for r in stamm["monat"]):
            dq += 1
    s_dq = schwelle(sw, "DATENQUALITAET", art)
    if S is not None and E is not None and s_dq and s_dq["GELB"] is not None:
        mas = {z["MA_ID"] for z in akt}
        offen = sum(r.get("STUNDEN", 0.0) for r in stamm["monat"] if r["VERTRAG_ID"] == "OFFEN" and r["MA_ID"] in mas
                    and C.per(S) <= r["PERIODE"] <= min(C.per(D), C.per(E)))
        if offen > s_dq["GELB"]:
            dq += 1
    m["DATENQUALITAET"] = dq
    res = []
    for ind in ORDER:
        s = schwelle(sw, ind, art)
        if ind not in anwendbar:
            e = "NA"
        elif ind == "DATENQUALITAET":
            e = "NA" if (s is None or not s["AKTIV"]) else ("GRAU" if dq > 0 else "GRUEN")
        else:
            e = bewerte(m[ind], s)
            if ind == "FORECAST" and e != "NA" and ((v.get("MAX_PT") is not None and k["FC_PT_ENDE"] is not None
                                                    and k["FC_PT_ENDE"] > v["MAX_PT"]) or
                                                   (v.get("MAX_EUR") is not None and k["FC_EUR_ENDE"] is not None
                                                    and k["FC_EUR_ENDE"] > v["MAX_EUR"])):
                e = "ROT"
        res.append((ind, e, m[ind]))
    amp, gruende = gesamt([(c, e) for c, e, _ in res])
    expo = k["MEHRKOSTEN_EUR"] or 0.0
    if dict((c, e) for c, e, _ in res)["ENTSCHEIDUNG"] == "ROT" and v.get("VERL_BEDARF") == "JA":
        expo += k["AVG_EUR_MONAT"] or 0.0
    return res, {"AMPEL": amp, "AMPEL_WERT": WERT[amp], "GRUENDE": "|".join(gruende), "EXPOSURE_EUR": expo,
                 "RISIKO_SCORE": WERT[amp] * 1000000 + expo}


def calc(stamm, D, intern_personenbezug=True):
    sw = load_schwellen()
    res, _, _, mas, prs = C.calc_all(stamm, D, {})
    vmap = {v["VERTRAG_ID"]: v for v in stamm["vertrag"]}
    detail, vout = {}, {}
    for vid, k in res.items():
        d, o = vertrag_ampel(vmap[vid], k, stamm, sw, D)
        vout[vid] = o
        for c, e, mw in d:
            detail["%s|%s" % (vid, c)] = {"ERGEBNIS": e, "MESSWERT": mw}
    names = {x["MA_ID"]: x for x in stamm["mitarbeiter"]}
    maout = {}
    for ma in mas:
        zs = [z for z in stamm["zuordnung"] if z["MA_ID"] == ma and z.get("AKTIV") is not False
              and z["VERTRAG_ID"] in res and (z["GUELTIG_AB"] or D) <= D <= (z["GUELTIG_BIS"] or D)
              and vmap[z["VERTRAG_ID"]]["START"] is not None and vmap[z["VERTRAG_ID"]]["START"] <= D
              <= vmap[z["VERTRAG_ID"]]["ENDE"]]
        if not intern_personenbezug and names.get(ma, {}).get("MA_ART") == "INTERN":
            maout[ma] = {"AMPEL": None, "AMPEL_WERT": None, "GRUENDE": None, "ANZ_KRITISCH": None}
            continue
        ueb = sum(z["AUSLASTUNG_PCT"] for z in zs if z.get("AUSLASTUNG_PCT") is not None)
        e_ueb = bewerte(ueb, schwelle(sw, "UEBERBUCHUNG", ""))
        items = [(vid, vout[vid]["AMPEL"]) for vid in sorted({z["VERTRAG_ID"] for z in zs})]
        amp, gruende = gesamt(items + [("UEBERBUCHUNG", e_ueb)])
        maout[ma] = {"AMPEL": amp, "AMPEL_WERT": WERT[amp], "GRUENDE": "|".join(gruende),
                     "ANZ_KRITISCH": sum(1 for _, a in items if a == "ROT")}
    prout = {}
    for pid, p in prs.items():
        mine = sorted(vid for vid in res if vmap[vid].get("PROJEKT_ID") == pid)
        e_pb = bewerte(div(p["FC_EUR"], p["BUDGET_EUR"]), schwelle(sw, "PROJEKTBUDGET", ""))
        items = [(vid, vout[vid]["AMPEL"]) for vid in mine]
        amp, gruende = gesamt(items + [("PROJEKTBUDGET", e_pb)])
        prout[pid] = {"AMPEL": amp, "AMPEL_WERT": WERT[amp], "GRUENDE": "|".join(gruende),
                      "ANZ_ROT": sum(1 for _, a in items if a == "ROT"),
                      "ANZ_GELB": sum(1 for _, a in items if a == "GELB"),
                      "ANZ_GRAU": sum(1 for _, a in items if a == "GRAU"),
                      "EXPOSURE_EUR": sum(vout[vid]["EXPOSURE_EUR"] for vid in mine)}
    return detail, vout, maout, prout


def build():
    out = ["ART;VARIANTE;SCHLUESSEL;FELD;WERT"]
    for var, ip in (("STANDARD", True), ("INTERN_AUS", False)):
        detail, vout, maout, prout = calc(T.STAMM, T.DATENSTAND, ip)
        for name, d in (("DETAIL", detail), ("VERTRAG", vout), ("MA", maout), ("PROJEKT", prout)):
            out.append("COUNT;%s;%s;;%d" % (var, name, len(d)))
        for key, d in (("DETAIL", detail), ("VERTRAG", vout), ("MA", maout), ("PROJEKT", prout)):
            for k in sorted(d):
                for f in sorted(d[k]):
                    out.append("%s;%s;%s;%s;%s" % (key, var, k, f, C.fmt(d[k][f])))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/ampel.csv ist nicht aktuell -> python3 tools/reference_ampel.py")
            return 1
        print("OK: Ampel-Golden-File aktuell")
        return 0
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/ampel.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
