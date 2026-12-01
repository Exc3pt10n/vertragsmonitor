"""Referenzimplementierung der Auswertungslisten (Spezifikation fuer modListen, docs Kap. 16.2/16.7), Phase 7b.

Eingaben: Szenarien aus tools/testdata_calc.py, Kennzahlen aus reference_calc, Ampeln aus reference_ampel
(Variante STANDARD). Erzeugt tests/golden/listen.csv, Format ART;SCHLUESSEL;FELD;WERT:
  COUNT;RISIKEN|AUSLAUF;;<Anzahl>
  RISIKEN;<VERTRAG_ID>;RANG;<1..n>
  AUSLAUF;<VERTRAG_ID>;RANG|KLASSE_ENDE|KLASSE_ENTSCHEIDUNG|TAGE_ENDE|TAGE_ENTSCHEIDUNG|VERLAENGERUNG;<Wert>

Regeln (Bezugstag ist der Datenstand D, wie bei den Ampeln):
  - L_Risiken: Vertraege mit Ampel ROT, GELB oder GRAU, absteigend nach RISIKO_SCORE, bei Gleichstand nach
    VERTRAG_ID aufsteigend (binaer).
  - L_Auslauf: nur Status AKTIV oder ENTWURF mit Start und Ende.
      TAGE_ENDE = ENDE - D; KLASSE_ENDE = 30/60/90 fuer 0 <= TAGE_ENDE <= 30/60/90, sonst leer.
      TAGE_ENTSCHEIDUNG = ENTSCHEIDUNG_BIS - D, nur wenn VERL_BEDARF <> NEIN und ENDE > D;
      KLASSE_ENTSCHEIDUNG = UEBERFAELLIG (< 0), 30/60/90 (<= 30/60/90), sonst leer.
      Aufgenommen, wenn KLASSE_ENDE oder KLASSE_ENTSCHEIDUNG gesetzt ist.
      VERLAENGERUNG (Managementfrage 8: "Leistung wird vermutlich weiter gebraucht") = KLASSE_ENTSCHEIDUNG gesetzt
      und (FC_PT_ENDE/BUDGET_PT >= Quote oder FC_EUR_ENDE/BUDGET_EUR >= Quote oder TREND = STEIGEND oder
      VERL_BEDARF = JA); Quote = Parameter VERL_HINWEIS_FC_QUOTE (0,9).
      Sortierung: ENDE aufsteigend, dann VERTRAG_ID.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_ampel as A  # noqa: E402
import reference_calc as C  # noqa: E402
import testdata_calc as T  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "listen.csv")
FC_QUOTE = 0.9


def risiken(res, vout):
    sel = [vid for vid in res if vout[vid]["AMPEL"] in ("ROT", "GELB", "GRAU")]
    # stabil: erst nach ID, dann nach Score absteigend
    sel.sort()
    sel.sort(key=lambda vid: -vout[vid]["RISIKO_SCORE"])
    return sel


def klasse(tage):
    for g in (30, 60, 90):
        if tage <= g:
            return str(g)
    return None


def auslauf_info(k, v, D, quote=FC_QUOTE):
    if (k.get("STATUS") or "").upper() not in ("AKTIV", "ENTWURF"):
        return None
    if k.get("START") is None or k.get("ENDE") is None:
        return None
    tage_ende = (k["ENDE"] - D).days
    kl_ende = klasse(tage_ende) if tage_ende >= 0 else None
    tage_ent, kl_ent = None, None
    if (v.get("VERL_BEDARF") or "").upper() != "NEIN" and k["ENDE"] > D and k.get("ENTSCHEIDUNG_BIS") is not None:
        tage_ent = (k["ENTSCHEIDUNG_BIS"] - D).days
        kl_ent = "UEBERFAELLIG" if tage_ent < 0 else klasse(tage_ent)
    if kl_ende is None and kl_ent is None:
        return None
    verl = False
    if kl_ent is not None:
        q_pt = A.div(k.get("FC_PT_ENDE"), k.get("BUDGET_PT"))
        q_eur = A.div(k.get("FC_EUR_ENDE"), k.get("BUDGET_EUR"))
        verl = ((q_pt is not None and q_pt >= quote) or (q_eur is not None and q_eur >= quote)
                or k.get("TREND") == "STEIGEND" or (v.get("VERL_BEDARF") or "").upper() == "JA")
    return {"KLASSE_ENDE": kl_ende, "KLASSE_ENTSCHEIDUNG": kl_ent, "TAGE_ENDE": tage_ende,
            "TAGE_ENTSCHEIDUNG": tage_ent, "VERLAENGERUNG": verl}


def auslauf(res, vmap, D):
    rows = {}
    for vid, k in res.items():
        info = auslauf_info(k, vmap[vid], D)
        if info is not None:
            rows[vid] = info
    order = sorted(rows, key=lambda vid: (res[vid]["ENDE"], vid))
    for i, vid in enumerate(order, 1):
        rows[vid]["RANG"] = i
    return rows


def build():
    D = T.DATENSTAND
    res, _, _, _, _ = C.calc_all(T.STAMM, D, {})
    _, vout, _, _ = A.calc(T.STAMM, D, True)
    vmap = {v["VERTRAG_ID"]: v for v in T.STAMM["vertrag"]}
    ris = risiken(res, vout)
    aus = auslauf(res, vmap, D)
    out = ["ART;SCHLUESSEL;FELD;WERT", "COUNT;RISIKEN;;%d" % len(ris), "COUNT;AUSLAUF;;%d" % len(aus)]
    for i, vid in enumerate(ris, 1):
        out.append("RISIKEN;%s;RANG;%d" % (vid, i))
    for vid in sorted(aus):
        for f in sorted(aus[vid]):
            out.append("AUSLAUF;%s;%s;%s" % (vid, f, C.fmt(aus[vid][f])))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/listen.csv ist nicht aktuell -> python3 tools/reference_listen.py")
            return 1
        print("OK: Listen-Golden-File aktuell")
        return 0
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/listen.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
