"""Konsistenzpruefung der Schema-Dateien und ihrer Verwendung im VBA-Code.

Aufruf: python3 tools/check_schema.py   (Exitcode 1 bei Fehlern)
"""
import glob
import os
import re
import sys

from schema_lib import (ROOT, SCHEMA, TYPES, SOURCES, SHEET_PREFIXES, load_schema,
                        read_csv, table_const, col_const)

# Zielfelder des Imports, die keine Tabellenspalte sind (Zwischenfelder fuer die Umrechnung)
IMPORT_ZWISCHENFELDER = {
    "VERTRAG": {"LIEFERANT_NAME", "MENGE", "MENGENEINHEIT", "TAGESSATZ", "LOESCHKZ"},
    "CATS": {"MA_NAME", "EINHEIT"},
    "MITARBEITER": set(),
    # Fremdleistungsmanagement Zuordnungen: Person <-> Bestellposition (docs Kap. 11.5)
    "ZUORDNUNG": {"PERNR_HR", "LIEFERANT_NAME", "MENGE", "MENGENEINHEIT", "PREIS", "WAEHRUNG",
                  "LEISTUNGSART", "PERS_SPERRKZ", "PERS_LOESCHKZ", "ZU_GELOESCHT"},
}
IMPORT_ZIELTABELLE = {
    "VERTRAG": ["tbl_Vertrag"],
    "CATS": ["tbl_CATS"],
    "MITARBEITER": ["tbl_Mitarbeiter"],
    "ZUORDNUNG": ["tbl_Zuordnung", "tbl_Mitarbeiter", "tbl_Vertrag"],
}
CONFIG_TYPES = {"NUM", "TEXT", "BOOL", "DATUM"}
FORMATS = {"TEXT", "DATUM_DE", "DATUM_SAP", "ZAHL_DE", "ZAHL_EN", "ZAHL_SAP"}
DIRECTIONS = {">=", "<=", ">", "<"}

errors = []


def err(where, msg):
    errors.append("%s: %s" % (where, msg))


def is_num(v):
    try:
        float(v)
        return True
    except ValueError:
        return False


def check_value(where, typ, v):
    if v == "":
        return
    if typ in ("ZAHL", "PROZENT", "NUM") and not is_num(v):
        err(where, "Wert '%s' ist keine Zahl (Punkt als Dezimaltrennzeichen)" % v)
    elif typ == "GANZZAHL" and not re.fullmatch(r"-?\d+", v):
        err(where, "Wert '%s' ist keine Ganzzahl" % v)
    elif typ == "BOOL" and v not in ("TRUE", "FALSE"):
        err(where, "Wert '%s' ist kein BOOL (TRUE/FALSE)" % v)
    elif typ in ("DATUM", "DATUMZEIT") and not re.fullmatch(r"\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?", v):
        err(where, "Datum '%s' nicht im Format JJJJ-MM-TT" % v)


def main():
    s = load_schema()
    tables = s["tables"]

    # --- Blaetter ---
    names = set()
    for sh in s["sheets"]:
        n = sh["BLATT"]
        w = "sheets.csv:%d" % sh["_line"]
        if n in names:
            err(w, "Blatt '%s' doppelt" % n)
        names.add(n)
        if len(n) > 31:
            err(w, "Blattname '%s' laenger als 31 Zeichen" % n)
        if not n.startswith(SHEET_PREFIXES):
            err(w, "Blattname '%s' ohne gueltiges Praefix %s" % (n, SHEET_PREFIXES))
        if re.search(r"[\[\]:*?/\\']", n):
            err(w, "Blattname '%s' enthaelt unzulaessige Zeichen" % n)
        if sh["TABELLE"] and not re.fullmatch(r"tbl_[A-Za-z0-9_]+", sh["TABELLE"]):
            err(w, "Tabellenname '%s' ungueltig (tbl_ + Buchstaben/Ziffern/_)" % sh["TABELLE"])
    tnames = [sh["TABELLE"] for sh in s["sheets"] if sh["TABELLE"]]
    for t in set(tnames):
        if tnames.count(t) > 1:
            err("sheets.csv", "Tabelle '%s' mehrfach" % t)

    # --- Spalten ---
    for c in s["orphans"]:
        err("columns.csv:%d" % c["_line"], "Tabelle '%s' nicht in sheets.csv" % c["TABELLE"])
    for tname, t in tables.items():
        if not t["columns"]:
            err("columns.csv", "Tabelle '%s' hat keine Spalten" % tname)
        seen = set()
        for c in t["columns"]:
            w = "columns.csv:%d" % c["_line"]
            if c["_ncols"] != 7:
                err(w, "erwartet 7 Felder, gefunden %d (Semikolon in Beschreibung?)" % c["_ncols"])
            if not re.fullmatch(r"[A-Z][A-Z0-9_]*", c["SPALTE"]):
                err(w, "Spaltenname '%s' ungueltig (GROSS_MIT_UNTERSTRICH)" % c["SPALTE"])
            if c["SPALTE"] in seen:
                err(w, "Spalte '%s' doppelt in %s" % (c["SPALTE"], tname))
            seen.add(c["SPALTE"])
            if c["TYP"] not in TYPES:
                err(w, "Typ '%s' unbekannt" % c["TYP"])
            if c["PFLICHT"] not in ("0", "1") or c["SCHLUESSEL"] not in ("0", "1"):
                err(w, "PFLICHT/SCHLUESSEL muss 0 oder 1 sein")
            if c["QUELLE"] not in SOURCES:
                err(w, "Quelle '%s' unbekannt" % c["QUELLE"])
    # gleiche Spaltennamen muessen tabellenuebergreifend denselben Typ haben (COL_-Konstanten sind global)
    types_by_col = {}
    for c in s["columns"]:
        types_by_col.setdefault(c["SPALTE"], set()).add(c["TYP"])
    for col, ts in types_by_col.items():
        if len(ts) > 1 and "WERT" not in ts:
            err("columns.csv", "Spalte '%s' hat in verschiedenen Tabellen unterschiedliche Typen %s" % (col, sorted(ts)))

    # --- Vorbelegungen ---
    _, seeds = read_csv(os.path.join(SCHEMA, "seeds.csv"))
    for sd in seeds:
        w = "seeds.csv:%d" % sd["_line"]
        if sd.get("MODUS") not in ("EINFUEGEN", "ERSETZEN"):
            err(w, "MODUS '%s' unbekannt (EINFUEGEN/ERSETZEN)" % sd.get("MODUS"))
        path = os.path.join(SCHEMA, sd["DATEI"])
        if not os.path.exists(path):
            err(w, "Datei %s fehlt" % sd["DATEI"])
            continue
        t = tables.get(sd["TABELLE"])
        if t is None:
            err(w, "Tabelle %s unbekannt" % sd["TABELLE"])
            continue
        coltypes = {c["SPALTE"]: c["TYP"] for c in t["columns"]}
        keys = [c["SPALTE"] for c in t["columns"] if c["SCHLUESSEL"] == "1"]
        header, rows = read_csv(path)
        for h in header:
            if h not in coltypes:
                err(sd["DATEI"], "Spalte '%s' gibt es in %s nicht" % (h, sd["TABELLE"]))
        for k in keys:
            if k not in header:
                err(sd["DATEI"], "Schluesselspalte '%s' fehlt" % k)
        seenkeys = set()
        for r in rows:
            wr = "%s:%d" % (sd["DATEI"], r["_line"])
            if r["_ncols"] != len(header):
                err(wr, "erwartet %d Felder, gefunden %d" % (len(header), r["_ncols"]))
            # Texte erscheinen auch in MsgBox (ANSI): nur Zeichen aus Windows-1252
            for h in header:
                bad = sorted({ch for ch in (r.get(h) or "") if not ch.encode("cp1252", "ignore")})
                if bad:
                    err(wr, "Zeichen %s nicht in Windows-1252 (MsgBox zeigt '?')" % "".join(bad))
            kv = tuple(r.get(k, "") for k in keys)
            if kv in seenkeys:
                err(wr, "Schluessel %s doppelt" % (kv,))
            seenkeys.add(kv)
            for h in header:
                typ = coltypes.get(h)
                if typ == "WERT":
                    typ = r.get("TYP", "TEXT")
                check_value(wr + " " + h, typ, r[h])
            if sd["TABELLE"] == "tbl_Config" and r["TYP"] not in CONFIG_TYPES:
                err(wr, "Config-TYP '%s' unbekannt" % r["TYP"])
            if sd["TABELLE"] == "tbl_Schwellwert" and r["RICHTUNG"] not in DIRECTIONS:
                err(wr, "RICHTUNG '%s' unbekannt" % r["RICHTUNG"])
            if sd["TABELLE"] == "tbl_ImportMapping":
                it = r["IMPORT_TYP"]
                if it not in IMPORT_ZIELTABELLE:
                    err(wr, "IMPORT_TYP '%s' unbekannt" % it)
                else:
                    zcols = {c["SPALTE"] for t in IMPORT_ZIELTABELLE[it] for c in tables[t]["columns"]}
                    if r["ZIELFELD"] not in zcols | IMPORT_ZWISCHENFELDER[it]:
                        err(wr, "ZIELFELD '%s' weder Spalte von %s noch Zwischenfeld" % (r["ZIELFELD"], ", ".join(IMPORT_ZIELTABELLE[it])))
                if r["FORMAT"] not in FORMATS:
                    err(wr, "FORMAT '%s' unbekannt" % r["FORMAT"])

    # --- Formulare ---
    form_types = {"FORM", "LABEL", "TEXTBOX", "COMBOBOX", "LISTBOX", "COMMANDBUTTON", "CHECKBOX",
                  "OPTIONBUTTON", "FRAME", "MULTIPAGE"}
    form_controls = {}
    for path in sorted(glob.glob(os.path.join(SCHEMA, "forms", "*.csv"))):
        rel = os.path.relpath(path, ROOT)
        header, rows = read_csv(path)
        if not rows or rows[0]["TYP"] != "FORM":
            err(rel, "erste Datenzeile muss TYP=FORM sein")
            continue
        fname = rows[0]["NAME"]
        if os.path.splitext(os.path.basename(path))[0] != fname:
            err(rel, "Dateiname passt nicht zum Formularnamen %s" % fname)
        names, kinds, pages = set(), {}, {}
        for r in rows[1:]:
            w = "%s:%d" % (rel, r["_line"])
            if r["_ncols"] != len(header):
                err(w, "erwartet %d Felder, gefunden %d" % (len(header), r["_ncols"]))
            if r["TYP"] not in form_types or r["TYP"] == "FORM":
                err(w, "Typ '%s' ungueltig" % r["TYP"])
            if not re.fullmatch(r"[a-z]{3}[A-Z][A-Za-z0-9]*", r["NAME"]):
                err(w, "Name '%s' ungueltig (Praefix + Grossbuchstabe, z. B. txtName)" % r["NAME"])
            if r["NAME"].lower() in names:
                err(w, "Name '%s' doppelt" % r["NAME"])
            for col in ("LEFT", "TOP", "WIDTH", "HEIGHT"):
                if not is_num(r[col] or "x"):
                    err(w, "%s fehlt oder ist keine Zahl" % col)
            par = r["PARENT"]
            if par:
                base, _, idx = par.partition(":")
                if base.lower() not in names:
                    err(w, "Container '%s' fehlt oder steht weiter unten" % par)
                elif idx and (kinds.get(base.lower()) != "MULTIPAGE" or int(idx) >= pages.get(base.lower(), 0)):
                    err(w, "Seite '%s' existiert nicht" % par)
                elif not idx and kinds.get(base.lower()) != "FRAME":
                    err(w, "Container '%s' ist kein FRAME" % par)
            names.add(r["NAME"].lower())
            kinds[r["NAME"].lower()] = r["TYP"]
            m = re.search(r"(?:^|\|)Pages=([^|]*)", r["EIGENSCHAFTEN"])
            if m:
                pages[r["NAME"].lower()] = len(m.group(1).split(","))
        form_controls[fname] = names
        if not os.path.exists(os.path.join(ROOT, "src", "forms", fname + ".bas")):
            err(rel, "Code-Datei src/forms/%s.bas fehlt" % fname)
    for path in glob.glob(os.path.join(ROOT, "src", "forms", "*.bas")):
        fname = os.path.splitext(os.path.basename(path))[0]
        if fname not in form_controls:
            err(os.path.relpath(path, ROOT), "keine Formularbeschreibung schema/forms/%s.csv" % fname)
            continue
        code = re.sub(r"'.*", "", open(path, encoding="ascii", errors="replace").read())
        for ident in set(re.findall(r"\b((?:txt|cbo|lst|cmd|lbl|fra|mpg|chk|opt)[A-Z][A-Za-z0-9]*)\b", code)):
            base = ident.split("_")[0]
            if base.lower() not in form_controls[fname]:
                err(os.path.relpath(path, ROOT), "Steuerelement '%s' nicht in der Formularbeschreibung" % base)

    # --- Verwendung im VBA-Code ---
    _, texts = read_csv(os.path.join(SCHEMA, "seeds", "texte.csv"))
    text_keys = {t["SCHLUESSEL"] for t in texts}
    valid_t = {table_const(n) for n in tables}
    valid_c = {col_const(c["SPALTE"]) for c in s["columns"]}
    code_files = glob.glob(os.path.join(ROOT, "src", "**", "*.*"), recursive=True) + \
        glob.glob(os.path.join(ROOT, "tests", "vba", "*.bas"))
    for path in code_files:
        if not path.endswith((".bas", ".cls")):
            continue
        rel = os.path.relpath(path, ROOT)
        code = open(path, encoding="ascii", errors="replace").read()
        stripped = re.sub(r"'.*", "", code)  # grobe Kommentarentfernung
        if not rel.endswith("modSchema.bas"):
            for m in set(re.findall(r"\bT_[A-Z0-9_]+\b", stripped)):
                if m not in valid_t:
                    err(rel, "Tabellenkonstante %s existiert nicht im Schema" % m)
            for m in set(re.findall(r"\bCOL_[A-Z0-9_]+\b", stripped)):
                if m not in valid_c:
                    err(rel, "Spaltenkonstante %s existiert nicht im Schema" % m)
            for m in re.findall(r'"tbl_[A-Za-z0-9_]+"', stripped):
                err(rel, "Tabellenname %s als Literal - modSchema-Konstante verwenden" % m)
        for m in set(re.findall(r'\bT\(\s*"([A-Z0-9_]+)"', stripped)):
            if m not in text_keys:
                err(rel, 'Textschluessel "%s" fehlt in schema/seeds/texte.csv' % m)

    if errors:
        print("\n".join("FEHLER " + e for e in errors))
        print("%d Fehler" % len(errors))
        return 1
    print("OK: Schema konsistent (%d Tabellen, %d Spalten)" % (len(tables), len(s["columns"])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
