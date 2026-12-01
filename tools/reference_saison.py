"""Referenz: Saisonfaktoren aus der Historie (docs Kap. 13.11), Spezifikation fuer modKonfiguration.SaisonFaktoren.

Eingabe: Beobachtungen (Vertrag, Periode JJJJMM, PT, AT) der letzten 24 Monate; nur AT >= 10.
  rg(Vertrag) = Summe PT / Summe AT ueber seine Beobachtungen (0 -> Vertrag ignoriert)
  q = (PT/AT) / rg;  S_roh(k) = Summe(q*AT) / Summe(AT) ueber Beobachtungen im Kalendermonat k
  S_norm(k) = S_roh(k) / Mittelwert(S_roh);  S(k) = 1 + lambda * (S_norm(k) - 1)
Nur gueltig, wenn alle 12 Kalendermonate je >= 20 Beobachtungen haben; sonst kein Ergebnis.
Testdaten: tests/data/saison_obs.csv (deterministisch erzeugt), Golden: tests/golden/saison.csv.
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OBS = os.path.join(ROOT, "tests", "data", "saison_obs.csv")
GOLDEN = os.path.join(ROOT, "tests", "golden", "saison.csv")
LAMBDA = 0.5
MUSTER = {1: 1.0, 2: 1.0, 3: 1.05, 4: 0.95, 5: 0.95, 6: 1.0, 7: 0.85, 8: 0.75, 9: 1.0, 10: 1.05, 11: 1.05, 12: 0.7}


def beobachtungen():
    """30 Vertraege x 24 Monate (2024-10 .. 2026-09), Rate je Vertrag 0.5..0.95, Saisonmuster, deterministisch."""
    obs = []
    for v in range(1, 31):
        rate = 0.5 + (v % 10) * 0.05
        y, m = 2024, 10
        for i in range(24):
            at = 20.0 + ((v * 7 + i * 3) % 4)      # 20..23 Arbeitstage
            if v == 30 and i < 3:
                at = 8.0                            # zu wenige Arbeitstage -> ignoriert
            stoer = 1.0 + (((v * 13 + i * 5) % 7) - 3) * 0.01
            pt = round(rate * at * MUSTER[m] * stoer, 4)
            obs.append(("V%02d" % v, y * 100 + m, pt, at))
            m += 1
            if m == 13:
                y, m = y + 1, 1
    return obs


def faktoren(obs, lam=LAMBDA, min_obs=20):
    obs = [o for o in obs if o[3] >= 10]
    sums = {}
    for vid, _, pt, at in obs:
        s = sums.setdefault(vid, [0.0, 0.0])
        s[0] += pt
        s[1] += at
    num = {k: 0.0 for k in range(1, 13)}
    den = {k: 0.0 for k in range(1, 13)}
    cnt = {k: 0 for k in range(1, 13)}
    for vid, per, pt, at in obs:
        rg = sums[vid][0] / sums[vid][1] if sums[vid][1] else 0.0
        if rg <= 0:
            continue
        k = per % 100
        num[k] += (pt / at) / rg * at
        den[k] += at
        cnt[k] += 1
    if any(cnt[k] < min_obs for k in range(1, 13)):
        return None, cnt
    roh = {k: num[k] / den[k] for k in range(1, 13)}
    mean = sum(roh.values()) / 12
    return {k: (roh[k], 1 + lam * (roh[k] / mean - 1)) for k in range(1, 13)}, cnt


def fmt(x):
    s = ("%.9f" % x).rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"


def build():
    obs = beobachtungen()
    data = "VERTRAG_ID;PERIODE;PT;AT\n" + "".join("%s;%d;%s;%s\n" % (v, p, fmt(pt), fmt(at)) for v, p, pt, at in obs)
    res, cnt = faktoren(obs)
    out = ["MONAT;S_ROH;S;ANZAHL"]
    for k in range(1, 13):
        out.append("%d;%s;%s;%d" % (k, fmt(res[k][0]), fmt(res[k][1]), cnt[k]))
    # zu wenig Daten: nur die ersten 10 Vertraege -> je Monat 20 Beobachtungen? (10 x 2 = 20) -> noch gueltig;
    # 9 Vertraege -> 18 < 20 -> ungueltig
    wenig, _ = faktoren([o for o in obs if int(o[0][1:]) <= 9])
    out.append("WENIG;%s;;" % ("GUELTIG" if wenig else "UNGUELTIG"))
    return data, "\n".join(out) + "\n"


def main():
    data, golden = build()
    if "--check" in sys.argv:
        ok = True
        for path, content in ((OBS, data), (GOLDEN, golden)):
            cur = open(path, encoding="utf-8", newline="").read() if os.path.exists(path) else ""
            if cur != content:
                print("FEHLER: %s ist nicht aktuell -> python3 tools/reference_saison.py" % os.path.relpath(path, ROOT))
                ok = False
        if ok:
            print("OK: Saison-Testdaten und Golden-File aktuell")
        return 0 if ok else 1
    for path, content in ((OBS, data), (GOLDEN, golden)):
        with open(path, "w", encoding="utf-8", newline="") as f:
            f.write(content)
    print("geschrieben: tests/data/saison_obs.csv, tests/golden/saison.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
