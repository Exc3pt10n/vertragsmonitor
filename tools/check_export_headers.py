"""Prueft das Import-Mapping gegen die Kopfzeilen der echten Exporte (tests/data/kopf_*_export.txt).

Nachbildung von modImport.NormHeader/BuildColumnMap: getrimmt, Mehrfach-Leerzeichen zu einem, Kleinbuchstaben.
Alle Pflichtfelder und die hier erwarteten Felder muessen erkannt werden.
Aufruf: python3 tools/check_export_headers.py [-v]
"""
import csv
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

FAELLE = [
    ("ZUORDNUNG", "kopf_flm_export.txt",
     ["PERNR", "PERNR_HR", "SAP_EBELN", "SAP_EBELP", "NACHNAME", "VORNAME", "BEZEICHNUNG", "LIEFERANT_ID",
      "LIEFERANT_NAME", "PREIS", "WAEHRUNG", "MENGE", "MENGENEINHEIT", "START", "ENDE", "GUELTIG_AB",
      "GUELTIG_BIS", "OE", "KOSTENSTELLE", "KONTIERUNG", "LEISTUNGSART", "PERS_SPERRKZ", "PERS_LOESCHKZ",
      "ZU_GELOESCHT"]),
    ("CATS", "kopf_cats_export.txt",
     ["PERNR", "MA_NAME", "DATUM", "STUNDEN", "KONTIERUNG", "SAP_EBELN", "SAP_EBELP", "LEISTUNGSART",
      "CATS_STATUS"]),
]


def norm(s):
    s = (s or "").replace(" ", " ").replace("\t", " ").strip()
    return re.sub(" +", " ", s).lower()


def mapping(typ):
    rows = []
    with open(os.path.join(ROOT, "schema", "seeds", "import_mapping.csv"), encoding="utf-8") as f:
        lines = [l for l in f if not l.startswith("#")]
    for r in csv.DictReader(lines, delimiter=";"):
        if r["IMPORT_TYP"] == typ:
            rows.append((r["ZIELFELD"], [norm(a) for a in r["QUELLSPALTE"].split("|")], r["PFLICHT"] == "TRUE"))
    return rows


def main():
    verbose = "-v" in sys.argv
    fehler = 0
    for typ, datei, erwartet in FAELLE:
        with open(os.path.join(ROOT, "tests", "data", datei), encoding="utf-8") as f:
            kopf = [norm(l.rstrip("\n")) for l in f if not l.startswith("#")]
        gefunden = {}
        for ziel, alts, pflicht in mapping(typ):
            for i, h in enumerate(kopf):
                if h and h in alts:
                    gefunden[ziel] = i + 1
                    break
            if ziel not in gefunden and (pflicht or ziel in erwartet):
                print("FEHLER: %s %s: Feld %s wird im echten Export nicht erkannt" % (typ, datei, ziel))
                fehler += 1
        if verbose:
            for ziel, sp in sorted(gefunden.items(), key=lambda x: x[1]):
                print("  %s %-16s <- Spalte %2d %s" % (typ, ziel, sp, kopf[sp - 1]))
    if fehler:
        sys.exit(1)
    print("OK: Import-Mapping erkennt die Pflicht- und Erwartungsfelder der echten Exporte (FLM, CATS)")


if __name__ == "__main__":
    main()
