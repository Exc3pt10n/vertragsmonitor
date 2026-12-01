"""Referenzimplementierung CATS-Import und Zuordnung (Spezifikation fuer modImportCATS / modCatsZuord).

Erzeugt tests/golden/cats_zuordnung.csv aus tools/testdata_cats.py. Format ART;VARIANTE;SCHLUESSEL;FELD;WERT:
  COUNT;;<Name>;;<Anzahl>                     Zaehler der Pruefung
  FEHLER;;<Excel-Zeile>;<Feld>;               Fehlerzeilen
  ZEILE;<Variante>;<Excel-Zeile>;<Feld>;<Wert> Zuordnung je importierter Buchung
  MONAT;<Variante>;<VERTRAG|MA|PERIODE|PROJEKT>;<Feld>;<Wert>  Verdichtung (tbl_CATS_Monat)
  KLAERUNG;<Variante>;<PERNR|KONTIERUNG|PERIODE|GRUND>;<Feld>;<Wert>  Klaerungsliste (L_Klaerung)
Varianten: STANDARD (R4 und R5 aus, Auslieferung) und R4R5 (beide an); Klaerungsliste nur STANDARD.

Regeln (docs Kap. 12.4/12.5):
  - Stunden: Einheit STD/H/leer = Stunden, TAG/T/PT = Tage x STD_JE_PT; Status != Filter -> nicht importiert.
  - Buchungen ausserhalb des Zeitraums werden nicht importiert (ein Hinweis mit Anzahl); ein Hinweis, wenn die
    erste/letzte Buchung mehr als 7 Tage nach Beginn/vor Ende des Zeitraums liegt; unlesbare optionale Felder -> Hinweis.
  - Hinweise: > 16 h je Buchung, Datum nach Stichtag, unbekannte Personalnummer (einer je PERNR),
    Monat im Zeitraum ohne Stunden in der Datei, aber mit Stunden im Bestand.
  - Kandidatenvertraege: aktive Zuordnung des MA am Datum (Gueltig ab/bis leer = offen), Vertrag
    nicht STORNIERT und nicht geloescht.
  - R0 manuelle Regel: PERNR gleich, Kontierung leer oder gleich, Datum im Zeitraum; spezifische
    Regel (mit Kontierung) vor allgemeiner, dann spaeteres Gueltig ab.
  - R1 Bestellbezug: genau ein Vertrag zu Bestellung/Position (ohne Position: zur Bestellung).
  - R2 Kandidaten mit Vertragskontierung = Buchungskontierung; R3 Kandidaten mit Vertragsprojekt =
    Projekt der Buchungskontierung (Kontierungsmuster); R4 alle Kandidaten (nur wenn aktiv).
    Genau einer -> zugeordnet; mehrere -> mehrdeutig (R5 oder OFFEN_MEHRDEUTIG); R3 nur, wenn R2
    keinen Kandidaten hat, R4 nur, wenn R2 und R3 keinen haben.
  - R5 (nur wenn aktiv): nach allen anderen Regeln, Buchungen nach Datum (bei gleichem Datum
    Dateireihenfolge). Verbrauch je Vertrag startet mit den PT aller R0-R4-Buchungen. Kandidaten nach
    Ende aufsteigend (leer zuletzt), dann Vertrags-ID; der erste mit Budget > 0 und Verbrauch < Budget
    gewinnt, sonst der erste.
  - Doppelte Personalnummern/Vertrags-IDs in den Stammdaten: der erste Eintrag gilt. Vergleiche von
    Kontierung und Projekt ohne Gross-/Kleinschreibung.
  - Ohne Treffer: OFFEN_PERNR (Personalnummer unbekannt) bzw. OFFEN.
  - PT = Stunden / STD_JE_PT des Vertrags (leer/0 -> Standard); bei OFFEN/IGNORIEREN Standard.
    EUR = PT x Tagessatz am Buchungsdatum (spaetestes Gueltig ab), ohne Tagessatz oder Vertrag leer.
  - Klaerungsliste: offene Buchungen (OFFEN*) je Personalnummer (normalisiert), Kontierung, Monat und
    Grund mit Anzahl, Stunden, erstem/letztem Datum und Vorschlag: zuerst Vertraege mit aktiver Zuordnung
    des MA, die den Zeitraum der Gruppe ueberschneidet, dann Vertraege im Projekt der Kontierung, je nach
    Vertrags-ID, ohne Doppelte. Sortierung: Stunden absteigend, dann Schluessel. RANG = Position.
  - Verdichtung je Vertrag (OFFEN* zusammengefasst als OFFEN, IGNORIEREN entfaellt), MA, Monat,
    Projekt (Vertragsprojekt bzw. Projekt der Kontierung): Summen Stunden, PT, EUR;
    ARBEITSTAGE = Arbeitstage des Monats innerhalb der Vertragslaufzeit (bei OFFEN leer).
"""
import datetime as dt
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_calendar as K  # noqa: E402
import testdata_cats as T  # noqa: E402
from reference_import_flm import extract, load_mapping, norm_key, unit_kind  # noqa: E402
from reference_import_flm import fmt as _fmt  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "cats_zuordnung.csv")
MAX_STD = 16.0


def fmt(v):
    """wie reference_import_flm.fmt, aber Zahl 0 als "0" (Rundung auf 4 Nachkommastellen)"""
    s = _fmt(v)
    if isinstance(v, float) and s in ("", "-0"):
        return "0"
    return s


def pattern_matches(text, pattern):
    rx = "".join(".*" if ch == "*" else re.escape(ch) for ch in pattern)
    return re.fullmatch(rx, text.strip(), re.I | re.S) is not None


def find_projekt(kont, muster):
    kont = (kont or "").strip()
    if not kont:
        return ""
    best = None
    for m, proj, prio in muster:
        if pattern_matches(kont, m):
            exact = kont.lower() == m.lower()
            if best is None or prio < best[2] or (prio == best[2] and exact and not best[3]):
                best = (m, proj, prio, exact)
    return best[1] if best else ""


def in_range(d, ab, bis):
    return (ab is None or ab <= d) and (bis is None or d <= bis)


class State:
    def __init__(self, stamm):
        # bei doppelten Schluesseln gilt der erste Eintrag
        self.ma = {}
        for m in stamm["mitarbeiter"]:
            if norm_key(m["PERNR"]):
                self.ma.setdefault(norm_key(m["PERNR"]), m["MA_ID"])
        self.v = {}
        for v in stamm["vertrag"]:
            if (v.get("STATUS") or "").upper() != "STORNIERT" and v.get("AKTIV", True) is not False:
                self.v.setdefault(v["VERTRAG_ID"], v)
        self.eb, self.eb0 = {}, {}
        for v in self.v.values():
            e = norm_key(v.get("SAP_EBELN"))
            if e:
                self.eb.setdefault(e + "/" + norm_key(v.get("SAP_EBELP")), []).append(v["VERTRAG_ID"])
                self.eb0.setdefault(e, []).append(v["VERTRAG_ID"])
        self.zu = {}
        for z in stamm["zuordnung"]:
            if z.get("AKTIV") is False or z["VERTRAG_ID"] not in self.v:
                continue
            self.zu.setdefault(z["MA_ID"], []).append((z["VERTRAG_ID"], z.get("GUELTIG_AB"), z.get("GUELTIG_BIS")))
        self.kond = {}
        for k in stamm["kondition"]:
            self.kond.setdefault(k["VERTRAG_ID"], []).append((k["GUELTIG_AB"], k["GUELTIG_BIS"], k["TAGESSATZ"]))
        self.muster = [(k["KONTIERUNG"], k["PROJEKT_ID"], k["PRIORITAET"]) for k in stamm["kontierung"]]
        self.ov = {}
        for o in stamm["override"]:
            self.ov.setdefault(norm_key(o["PERNR"]), []).append(o)

    def std(self, vid):
        s = self.v[vid].get("STD_JE_PT") if vid in self.v else None
        return s if s else T.STD_JE_PT

    def rate(self, vid, d):
        best = None
        for ab, bis, satz in self.kond.get(vid, []):
            if in_range(d, ab, bis) and (best is None or ab > best[0]):
                best = (ab, satz)
        return best[1] if best else None


def cascade(row, st, r4):
    """-> (VERTRAG_ID, REGEL, Kandidaten fuer R5 oder None)"""
    pk = norm_key(row["PERNR"])
    d = row["DATUM"]
    kont = (row.get("KONTIERUNG") or "").strip()
    best = None
    for o in st.ov.get(pk, []):
        ok = (o["KONTIERUNG"] or "").strip()
        if (not ok or ok.lower() == kont.lower()) and in_range(d, o["GUELTIG_AB"], o["GUELTIG_BIS"]):
            score = (1 if ok else 0, o["GUELTIG_AB"])
            if best is None or score > best[0]:
                best = (score, o["VERTRAG_ID"])
    if best:
        return best[1], "R0", None
    e = norm_key(row.get("SAP_EBELN"))
    if e:
        p = norm_key(row.get("SAP_EBELP"))
        c = st.eb.get(e + "/" + p, []) if p else st.eb0.get(e, [])
        if len(c) == 1:
            return c[0], "R1", None
    ma = st.ma.get(pk)
    if not ma:
        return "OFFEN", "OFFEN_PERNR", None
    cands = []
    for vid, ab, bis in st.zu.get(ma, []):
        if in_range(d, ab, bis) and vid not in cands:
            cands.append(vid)
    levels = [("R2", [v for v in cands if kont and (st.v[v].get("KONTIERUNG") or "").strip().lower() == kont.lower()])]
    proj = row["PROJEKT_ID"]
    levels.append(("R3", [v for v in cands if proj and (st.v[v].get("PROJEKT_ID") or "").strip().lower() == proj.lower()]))
    if r4:
        levels.append(("R4", cands))
    for name, c in levels:
        if len(c) == 1:
            return c[0], name, None
        if len(c) > 1:
            return "OFFEN", "OFFEN_MEHRDEUTIG", c
    return "OFFEN", "OFFEN", None


def assign(rows, st, r4, r5):
    pending = []
    for i, r in enumerate(rows):
        r["PROJEKT_ID"] = find_projekt(r.get("KONTIERUNG"), st.muster)
        vid, regel, cands = cascade(r, st, r4)
        r["VERTRAG_ID"], r["ZUORD_REGEL"] = vid, regel
        if cands and r5:
            pending.append((r["DATUM"], i, cands))
        value(r, st)
    if pending:
        cons = {}
        for r in rows:
            if r["ZUORD_REGEL"] in ("R0", "R1", "R2", "R3", "R4") and r["VERTRAG_ID"] in st.v:
                cons[r["VERTRAG_ID"]] = cons.get(r["VERTRAG_ID"], 0.0) + r["PT"]
        for _, i, cands in sorted(pending, key=lambda x: (x[0], x[1])):
            order = sorted(cands, key=lambda v: (st.v[v].get("ENDE") is None, st.v[v].get("ENDE") or dt.date.max, v))
            pick = order[0]
            for v in order:
                b = st.v[v].get("BUDGET_PT") or 0.0
                if b > 0 and cons.get(v, 0.0) < b:
                    pick = v
                    break
            r = rows[i]
            r["VERTRAG_ID"], r["ZUORD_REGEL"] = pick, "R5"
            value(r, st)
            cons[pick] = cons.get(pick, 0.0) + r["PT"]
    for r in rows:
        r["JAHR"], r["MONAT"] = r["DATUM"].year, r["DATUM"].month


def value(r, st):
    vid = r["VERTRAG_ID"]
    if vid in st.v:
        r["PT"] = r["STUNDEN"] / st.std(vid)
        satz = st.rate(vid, r["DATUM"])
        r["EUR"] = r["PT"] * satz if satz is not None else None
    else:
        r["PT"] = r["STUNDEN"] / T.STD_JE_PT
        r["EUR"] = None


def aggregate(rows, st):
    fmap = K.day_factor_map(T.LAND, range(2025, 2028))
    out = {}
    for r in rows:
        vid = r["VERTRAG_ID"]
        if vid == "IGNORIEREN":
            continue
        if vid in st.v:
            ma, proj = st.ma.get(norm_key(r["PERNR"]), ""), st.v[vid].get("PROJEKT_ID") or ""
        else:
            vid, ma, proj = "OFFEN", st.ma.get(norm_key(r["PERNR"]), ""), r["PROJEKT_ID"]
        per = r["DATUM"].year * 100 + r["DATUM"].month
        key = "%s|%s|%d|%s" % (vid, ma, per, proj)
        a = out.setdefault(key, {"STUNDEN": 0.0, "PT": 0.0, "EUR": None, "ARBEITSTAGE": None})
        a["STUNDEN"] += r["STUNDEN"]
        a["PT"] += r["PT"]
        if r["EUR"] is not None:
            a["EUR"] = (a["EUR"] or 0.0) + r["EUR"]
        if vid in st.v:
            m0 = dt.date(r["DATUM"].year, r["DATUM"].month, 1)
            m1 = (m0.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
            v = st.v[vid]
            a["ARBEITSTAGE"] = K.workdays(max(m0, v["START"]), min(m1, v["ENDE"]), fmap)
    return out


def overlaps(ab, bis, von, bis2):
    return (ab is None or ab <= bis2) and (bis is None or bis >= von)


def vorschlag(st, ma, proj, von, bis):
    a = sorted({vid for vid, ab, b in st.zu.get(ma, []) if overlaps(ab, b, von, bis)}) if ma else []
    p = sorted(v for v, rec in st.v.items()
               if proj and (rec.get("PROJEKT_ID") or "").strip().lower() == proj.strip().lower() and v not in a)
    return a + p


def klaerung(rows, st):
    groups = {}
    for r in rows:
        if r["VERTRAG_ID"] in st.v or r["VERTRAG_ID"] == "IGNORIEREN":
            continue
        pk = norm_key(r["PERNR"])
        per = r["DATUM"].year * 100 + r["DATUM"].month
        key = "%s|%s|%d|%s" % (pk, (r.get("KONTIERUNG") or "").strip(), per, r["ZUORD_REGEL"])
        g = groups.setdefault(key, {"BUCHUNGEN": 0, "STUNDEN": 0.0, "VON": r["DATUM"], "BIS": r["DATUM"],
                                    "MA": st.ma.get(pk, ""), "PROJ": r["PROJEKT_ID"]})
        g["BUCHUNGEN"] += 1
        g["STUNDEN"] += r["STUNDEN"]
        g["VON"] = min(g["VON"], r["DATUM"])
        g["BIS"] = max(g["BIS"], r["DATUM"])
    order = sorted(groups, key=lambda k: (-groups[k]["STUNDEN"], k))
    for i, k in enumerate(order, 1):
        g = groups[k]
        g["RANG"] = i
        g["VORSCHLAG"] = ",".join(vorschlag(st, g["MA"], g["PROJ"], g["VON"], g["BIS"]))
    return groups


def prepare(sheet):
    """Extraktion, Einheit, Statusfilter, Zeitraum -> (rows, errors, counts, warnings)"""
    records, errors = extract(sheet, load_mapping("CATS"))
    rows, counts, warn = [], {"GEFILTERT": 0, "AUSSERHALB": 0}, 0
    unknown = set()
    st = State(T.STAMM)
    filt = [s.strip() for s in re.split(r"[,|]", T.STATUS_FILTER) if s.strip()]
    for rec in records:
        if filt and "CATS_STATUS" in rec and rec["CATS_STATUS"] not in filt:
            counts["GEFILTERT"] += 1
            continue
        if not (T.PERIODE_VON <= rec["DATUM"] <= T.PERIODE_BIS):
            counts["AUSSERHALB"] += 1
            continue
        kind, ok = unit_kind(rec.get("EINHEIT"))
        if not ok:
            warn += 1
        h = rec["STUNDEN"] * (T.STD_JE_PT if kind == "D" else 1.0)
        if abs(h) > MAX_STD:
            warn += 1
        if rec["DATUM"] > T.STICHTAG:
            warn += 1
        pk = norm_key(rec["PERNR"])
        if pk not in st.ma and pk not in unknown:
            unknown.add(pk)
            warn += 1
        r = dict(rec)
        r["STUNDEN"] = h
        rows.append(r)
    if counts["AUSSERHALB"]:
        warn += 1
    if rows:   # Datei deckt den Zeitraum nicht ab (z. B. Wochenexport): Periodenersatz loescht ohne Ersatz
        lo, hi = min(r["DATUM"] for r in rows), max(r["DATUM"] for r in rows)
        if (lo - T.PERIODE_VON).days > 7 or (T.PERIODE_BIS - hi).days > 7:
            warn += 1
    warn += len(extract.warnings)
    counts["IMPORT"] = len(rows)
    return rows, errors, counts, warn


def build():
    sheet = [list(r) for r in T.TITLE_ROWS] + [T.HEADERS] + [list(r) for r in T.ROWS]
    sheet = [r + [None] * (len(T.HEADERS) - len(r)) for r in sheet]
    sheet = [[dt.datetime(c.year, c.month, c.day) if isinstance(c, dt.date) else c for c in r] for r in sheet]
    out = ["ART;VARIANTE;SCHLUESSEL;FELD;WERT"]
    rows, errors, counts, warn = prepare(sheet)
    for k in ("IMPORT", "GEFILTERT", "AUSSERHALB"):
        out.append("COUNT;;%s;;%d" % (k, counts[k]))
    out.append("COUNT;;FEHLER;;%d" % len(errors))
    out.append("COUNT;;WARNUNG;;%d" % warn)
    for row, field in errors:
        out.append("FEHLER;;%d;%s;" % (row, field))
    st = State(T.STAMM)
    for variante, r4, r5 in (("STANDARD", False, False), ("R4R5", True, True)):
        rs = [dict(r) for r in rows]
        assign(rs, st, r4, r5)
        for r in rs:
            for f in ("VERTRAG_ID", "ZUORD_REGEL", "PROJEKT_ID", "STUNDEN", "PT", "EUR"):
                out.append("ZEILE;%s;%d;%s;%s" % (variante, r["_ROW"], f, fmt(r.get(f))))
        if variante == "STANDARD":
            kl = klaerung(rs, st)
            out.append("COUNT;%s;KLAERUNG;;%d" % (variante, len(kl)))
            for k in sorted(kl):
                for f in ("RANG", "BUCHUNGEN", "STUNDEN", "VON", "BIS", "VORSCHLAG"):
                    out.append("KLAERUNG;%s;%s;%s;%s" % (variante, k, f, fmt(kl[k][f])))
        agg = aggregate(rs, st)
        out.append("COUNT;%s;MONAT;;%d" % (variante, len(agg)))
        for k in sorted(agg):
            for f in ("STUNDEN", "PT", "EUR", "ARBEITSTAGE"):
                out.append("MONAT;%s;%s;%s;%s" % (variante, k, f, fmt(agg[k][f])))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/cats_zuordnung.csv ist nicht aktuell -> python3 tools/reference_cats.py")
            return 1
        print("OK: CATS-Golden-File aktuell")
        return 0
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/cats_zuordnung.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
