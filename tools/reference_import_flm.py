"""Referenzimplementierung des FLM-Imports (Spezifikation fuer modImport/modImportFLM).

Berechnet aus tools/testdata_flm.py das erwartete Importergebnis bei leerem Datenbestand
und schreibt es nach tests/golden/import_flm.csv. Der VBA-Test (modTest_Import) liest
tests/data/flm_sample.xlsx, fuehrt Extract + Analyze aus und vergleicht.

Aufruf:  python3 tools/reference_import_flm.py [--check]

Regeln (docs Kap. 11.5):
  Kopfzeile   erste Zeile (max. 30), in der mind. die Haelfte der Pflichtfelder per Spaltenname erkannt wird
  Spalten     Abgleich der Ueberschrift (getrimmt, ohne Gross-/Kleinschreibung) mit den |-Alternativen
  Zeilen      leere Zeilen werden uebersprungen; fehlendes oder unlesbares Pflichtfeld -> FEHLER, Zeile wird
              nicht verarbeitet; unlesbares optionales Feld -> Hinweis, Feld bleibt leer; 00.00.0000 = leer;
              doppelte Zeile (Person, Position, Gueltig ab) -> Hinweis, nur einmal verarbeitet;
              Zuordnung geloescht (Loeschkz-Zuordnung wahr) -> Hinweis, nicht verarbeitet
  Einheit     STD/H/STUNDE(N) = Stunden, TAG(E)/PT/T = Tage, leer = Stunden, sonst Hinweis + Stunden
  Vertrag     Schluessel EBELN/EBELP (ohne fuehrende Nullen); erste nicht leere Werte fuer Kurztext,
              Lieferant, PSP; Laufzeit = min(Beginn) .. max(Ende); Preis = erster Preis;
              Menge = Summe der Zeilen (FLM_MENGE_JE_PERSON) sonst Maximum;
              Stunden: Budget PT = Menge / 8, Tagessatz = Preis * 8; Tage: Budget PT = Menge, Tagessatz = Preis;
              Budget EUR = Menge * Preis (ohne jede Menge: Budget bleibt leer). Neu: EXTERN_DL, ENTWURF.
              Hinweise: Ende ab Jahr 2100 (SAP 31.12.9999) = offen, Ende vor Beginn, Waehrung nicht EUR.
              Hinweis, wenn eine Position mehr als eine Person hat (fachlich: genau eine Person je Position, F4).
  Mitarbeiter Schluessel Personalnummer ohne fuehrende Nullen; erste nicht leere Werte; Sperr- oder
              Loeschkennzeichen wahr (true/wahr/x/ja/1) -> STATUS INAKTIV + Hinweis, sonst AKTIV; neu: EXTERN, CATS-relevant
  Lieferant   ID -> erster nicht leerer Name
  Zuordnung   Schluessel Person + Vertrag + Gueltig ab (leer -> Vertragsbeginn); Gueltig bis leer -> Vertragsende;
              Kontingent PT = Zeilenmenge umgerechnet (nur bei FLM_MENGE_JE_PERSON)
"""
import csv
import datetime as dt
import io
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import testdata_flm as T  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden", "import_flm.csv")
STD_JE_PT = 8.0
MENGE_JE_PERSON = True
OFFEN_AB_JAHR = 2100       # Vertragsende ab diesem Jahr = offen (SAP 31.12.9999)


def load_mapping(import_typ="ZUORDNUNG"):
    path = os.path.join(ROOT, "schema", "seeds", "import_mapping.csv")
    text = open(path, encoding="utf-8").read()
    lines = [l for l in text.splitlines() if l.strip() and not l.startswith("#")]
    rows = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=";"))
    hdr = rows[0]
    out = []
    for r in rows[1:]:
        d = dict(zip(hdr, r))
        if d["IMPORT_TYP"] == import_typ:
            out.append((d["ZIELFELD"], [a.strip() for a in d["QUELLSPALTE"].split("|")], d["PFLICHT"] == "TRUE",
                        d["FORMAT"]))
    return out


def norm_header(s):
    return " ".join(str(s).replace(" ", " ").split()).lower() if s is not None else ""


def norm_key(v):
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(int(v)) if float(v).is_integer() else str(v)
    s = str(v).strip()
    if s.isdigit():
        s = s.lstrip("0") or "0"
    return s


def text_value(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (int, float)):
        return str(v)
    return str(v).replace(" ", " ").strip()


def parse_date(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if isinstance(v, str) and v.strip() in ("00.00.0000", "0", "00000000"):
        return None, True       # SAP-Leerdatum
    if isinstance(v, dt.datetime):
        return v.date(), True
    s = str(v).strip().split(" ")[0]
    try:
        if "." in s:
            d, m, y = [int(x) for x in s.split(".")]
            if y < 100:
                y += 2000 if y < 50 else 1900
            return dt.date(y, m, d), True
        if len(s) == 8 and s.isdigit():
            return dt.date(int(s[:4]), int(s[4:6]), int(s[6:])), True
        if "-" in s:
            y, m, d = [int(x) for x in s.split("-")]
            return dt.date(y, m, d), True
    except ValueError:
        return None, False
    return None, False


def parse_number(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().replace(" ", "")
    neg = s.endswith("-") or s.startswith("-")
    s = s.strip("-")
    s = s.replace(".", "").replace(",", ".")
    try:
        x = float(s)
    except ValueError:
        return None, False
    return (-x if neg else x), True


def find_header(sheet_rows, mapping):
    required = [m for m in mapping if m[2]]
    for i, row in enumerate(sheet_rows[:30]):
        names = {norm_header(c) for c in row}
        hits = sum(1 for m in required if any(norm_header(a) in names for a in m[1]))
        if required and hits * 2 >= len(required):
            return i
    return None


def column_map(header_row, mapping):
    cmap = {}
    for field, alts, _, _ in mapping:
        for idx, c in enumerate(header_row):
            if norm_header(c) in [norm_header(a) for a in alts]:
                cmap[field] = idx
                break
    return cmap


def extract(sheet_rows, mapping):
    """-> (records, errors); records: dict field->value plus _ROW (Excel-Zeile)."""
    h = find_header(sheet_rows, mapping)
    cmap = column_map(sheet_rows[h], mapping)
    records, errors, warnings = [], [], []
    extract.warnings = warnings
    for i in range(h + 1, len(sheet_rows)):
        row = sheet_rows[i]
        if all(c is None or (isinstance(c, str) and not c.strip()) for c in row):
            continue
        excel_row = i + 1
        rec, bad = {"_ROW": excel_row}, False
        for field, _, required, fmt in mapping:
            if field not in cmap:
                continue
            raw = row[cmap[field]] if cmap[field] < len(row) else None
            if fmt.startswith("DATUM"):
                val, ok = parse_date(raw)
            elif fmt.startswith("ZAHL"):
                val, ok = parse_number(raw)
            else:
                val, ok = text_value(raw), True
            if not ok:
                if required:
                    errors.append((excel_row, field))
                    bad = True
                else:
                    warnings.append((excel_row, field))   # optionales Feld unlesbar: Hinweis, Feld leer
                continue
            if required and (val is None or val == ""):
                errors.append((excel_row, field))
                bad = True
                continue
            rec[field] = val
        if not bad:
            records.append(rec)
    return records, errors


def unit_kind(u):
    u = (u or "").strip().upper()
    if u in ("", "STD", "H", "STUNDE", "STUNDEN"):
        return "H", True
    if u in ("TAG", "TAGE", "PT", "T"):
        return "D", True
    return "H", False


def is_true(v):
    """Wahrheitswert aus SAP-Export: true/wahr/x/ja/1 (Excel liefert Boolean je nach Sprache als True/Wahr)."""
    return str(v or "").strip().lower() in ("true", "wahr", "x", "ja", "1")


def analyze(records):
    hints = 0
    lief, ma, vertr, zu = {}, {}, {}, {}
    order_v = []
    seen = set()
    for r in records:
        if is_true(r.get("ZU_GELOESCHT")):
            hints += 1          # geloeschte Personenzuordnung: Zeile wird nicht importiert
            continue
        pk = norm_key(r.get("PERNR"))
        vk = norm_key(r.get("SAP_EBELN")) + "/" + norm_key(r.get("SAP_EBELP"))
        dk = pk + "|" + vk + "|" + (r["GUELTIG_AB"].isoformat() if r.get("GUELTIG_AB") else "")
        if dk in seen:
            hints += 1          # doppelte Zeile (Person, Position, Gueltig ab): nur einmal zaehlen
            continue
        seen.add(dk)
        lid = r.get("LIEFERANT_ID", "")
        if lid:
            l = lief.setdefault(lid, {"NAME": ""})
            if not l["NAME"] and r.get("LIEFERANT_NAME"):
                l["NAME"] = r["LIEFERANT_NAME"]
        m = ma.setdefault(pk, {"PERNR": r.get("PERNR"), "STATUS": "AKTIV"})
        for f in ("NACHNAME", "VORNAME", "OE", "KOSTENSTELLE", "LIEFERANT_ID"):
            if not m.get(f) and r.get(f):
                m[f] = r[f]
        if is_true(r.get("PERS_SPERRKZ")) or is_true(r.get("PERS_LOESCHKZ")):
            m["STATUS"] = "INAKTIV"
        if vk not in vertr:
            order_v.append(vk)
            vertr[vk] = {"rows": []}
        vertr[vk]["rows"].append(r)
    for pk, m in ma.items():
        if m["STATUS"] == "INAKTIV":
            hints += 1

    out_v, out_k = {}, {}
    for vk in order_v:
        rows = vertr[vk]["rows"]
        first = lambda f: next((x[f] for x in rows if x.get(f) not in (None, "")), None)  # noqa: E731
        kind, ok = unit_kind(rows[0].get("MENGENEINHEIT"))
        if not ok:
            hints += 1
        qtys = [x.get("MENGE") or 0.0 for x in rows]
        has_qty = any(x.get("MENGE") is not None for x in rows)
        qty = sum(qtys) if MENGE_JE_PERSON else max(qtys)
        if len({norm_key(x.get("PERNR")) for x in rows}) >= 2:
            hints += 1          # mehrere Personen auf einer Bestellposition (erwartet: genau eine, F4)
        if any((x.get("WAEHRUNG") or "EUR").upper() != "EUR" for x in rows):
            hints += 1          # Fremdwaehrung: Betraege werden als EUR gelesen
        price = first("PREIS")
        starts = [x["START"] for x in rows if x.get("START")]
        ends = [x["ENDE"] for x in rows if x.get("ENDE") and x["ENDE"].year < OFFEN_AB_JAHR]
        if any(x.get("ENDE") and x["ENDE"].year >= OFFEN_AB_JAHR for x in rows):
            hints += 1          # offenes SAP-Ende (31.12.9999): Laufzeitende bleibt leer
        if starts and ends and max(ends) < min(starts):
            hints += 1          # Ende vor Beginn
        v = {"BEZEICHNUNG": first("BEZEICHNUNG"), "LIEFERANT_ID": first("LIEFERANT_ID"),
             "KONTIERUNG": first("KONTIERUNG"), "START": min(starts) if starts else None,
             "ENDE": max(ends) if ends else None, "VERTRAGSART": "EXTERN_DL", "STATUS": "ENTWURF"}
        if kind == "H":
            v["ABRECH_EINHEIT"] = "STUNDE"
            v["BUDGET_PT"] = qty / STD_JE_PT if has_qty else None
        else:
            v["ABRECH_EINHEIT"] = "TAG"
            v["BUDGET_PT"] = qty if has_qty else None
        if price is not None:
            if has_qty:
                v["BUDGET_EUR"] = qty * price
            k = {"GUELTIG_AB": v["START"], "GUELTIG_BIS": v["ENDE"],
                 "TAGESSATZ": price * STD_JE_PT if kind == "H" else price}
            if kind == "H":
                k["STUNDENSATZ"] = price
            out_k[vk] = k
        out_v[vk] = v
        for x in rows:
            pk = norm_key(x.get("PERNR"))
            ab = x.get("GUELTIG_AB") or v["START"]
            bis = x.get("GUELTIG_BIS") or v["ENDE"]
            z = {"GUELTIG_AB": ab, "GUELTIG_BIS": bis}
            if MENGE_JE_PERSON and x.get("MENGE") is not None:
                z["KONTINGENT_PT"] = x["MENGE"] / STD_JE_PT if kind == "H" else x["MENGE"]
            zu.setdefault(pk + "|" + vk + "|" + (ab.isoformat() if ab else ""), z)
    return lief, ma, out_v, out_k, zu, hints


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        s = ("%.4f" % v).rstrip("0").rstrip(".")
        return s
    return str(v)


def build():
    mapping = load_mapping()
    sheet = [r for r in T.TITLE_ROWS] + [T.HEADERS] + [list(r) for r in T.ROWS]
    sheet = [r + [None] * (len(T.HEADERS) - len(r)) for r in sheet]
    records, errors = extract(sheet, mapping)
    lief, ma, vertr, kond, zu, hints = analyze(records)
    out = ["ART;BEREICH;SCHLUESSEL;FELD;WERT"]
    for name, n in (("LIEFERANT", len(lief)), ("MITARBEITER", len(ma)), ("VERTRAG", len(vertr)),
                    ("KONDITION", len(kond)), ("ZUORDNUNG", len(zu))):
        out.append("COUNT;%s;NEU;;%d" % (name, n))
    out.append("COUNT;FEHLER;;;%d" % len(errors))
    out.append("COUNT;HINWEIS;;;%d" % (hints + len(extract.warnings)))
    for row, field in errors:
        out.append("FEHLER;;%d;%s;" % (row, field))
    for k, v in lief.items():
        out.append("FELD;LIEFERANT;%s;NAME;%s" % (k, fmt(v["NAME"])))
    for k, v in ma.items():
        for f in ("NACHNAME", "VORNAME", "OE", "KOSTENSTELLE", "LIEFERANT_ID", "STATUS"):
            out.append("FELD;MITARBEITER;%s;%s;%s" % (k, f, fmt(v.get(f))))
    for k, v in vertr.items():
        for f in ("BEZEICHNUNG", "LIEFERANT_ID", "KONTIERUNG", "START", "ENDE", "ABRECH_EINHEIT", "BUDGET_PT",
                  "BUDGET_EUR", "VERTRAGSART", "STATUS"):
            out.append("FELD;VERTRAG;%s;%s;%s" % (k, f, fmt(v.get(f))))
    for k, v in kond.items():
        for f in ("GUELTIG_AB", "GUELTIG_BIS", "TAGESSATZ", "STUNDENSATZ"):
            out.append("FELD;KONDITION;%s;%s;%s" % (k, f, fmt(v.get(f))))
    for k, v in zu.items():
        for f in ("GUELTIG_AB", "GUELTIG_BIS", "KONTINGENT_PT"):
            out.append("FELD;ZUORDNUNG;%s;%s;%s" % (k, f, fmt(v.get(f))))
    return "\n".join(out) + "\n"


def main():
    content = build()
    if "--check" in sys.argv:
        cur = open(GOLDEN, encoding="utf-8", newline="").read() if os.path.exists(GOLDEN) else ""
        if cur != content:
            print("FEHLER: tests/golden/import_flm.csv ist nicht aktuell -> python3 tools/reference_import_flm.py")
            return 1
        print("OK: FLM-Golden-File aktuell")
        return 0
    os.makedirs(os.path.dirname(GOLDEN), exist_ok=True)
    with open(GOLDEN, "w", encoding="utf-8", newline="") as f:
        f.write(content)
    print("geschrieben: tests/golden/import_flm.csv (%d Zeilen)" % content.count("\n"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
