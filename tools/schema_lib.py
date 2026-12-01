"""Gemeinsame Hilfsfunktionen zum Lesen der Schema-Dateien (schema/*.csv).

Format aller CSV-Dateien: UTF-8, Trennzeichen ';', Anfuehrungszeichen '"',
Zeilen die mit '#' beginnen sind Kommentare.
"""
import csv
import io
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCHEMA = os.path.join(ROOT, "schema")

TYPES = {"TEXT", "DATUM", "DATUMZEIT", "ZAHL", "GANZZAHL", "PROZENT", "BOOL", "WERT"}
SOURCES = {"S", "E", "C", "Y"}
SHEET_PREFIXES = ("UI_", "DB_", "L_", "D_", "R_", "S_", "X_")


def read_csv(path):
    """Liest eine Schema-CSV und liefert (header, rows) - rows als Liste von Dicts mit Zeilennummer."""
    with open(path, encoding="utf-8-sig", newline="") as f:
        lines = [(i + 1, line) for i, line in enumerate(f.read().splitlines())]
    data = [(n, l) for n, l in lines if l.strip() and not l.lstrip().startswith("#")]
    if not data:
        return [], []
    reader = csv.reader(io.StringIO("\n".join(l for _, l in data)), delimiter=";", quotechar='"')
    parsed = list(reader)
    header = parsed[0]
    rows = []
    for (lineno, _), values in zip(data[1:], parsed[1:]):
        row = {h: (values[i] if i < len(values) else "") for i, h in enumerate(header)}
        row["_line"] = lineno
        row["_ncols"] = len(values)
        rows.append(row)
    return header, rows


def load_schema():
    """Liefert dict mit sheets (Liste), tables (dict name -> {sheet, desc, columns[]})."""
    _, sheets = read_csv(os.path.join(SCHEMA, "sheets.csv"))
    _, cols = read_csv(os.path.join(SCHEMA, "columns.csv"))
    tables = {}
    for s in sheets:
        if s["TABELLE"]:
            tables[s["TABELLE"]] = {"sheet": s["BLATT"], "desc": s["BESCHREIBUNG"], "columns": []}
    orphan = []
    for c in cols:
        t = tables.get(c["TABELLE"])
        if t is None:
            orphan.append(c)
        else:
            t["columns"].append(c)
    with open(os.path.join(SCHEMA, "schema_version.txt"), encoding="utf-8") as f:
        version = int(f.read().strip())
    return {"sheets": sheets, "tables": tables, "columns": cols, "orphans": orphan, "version": version}


def table_const(name):
    """tbl_CATS_Monat -> T_CATS_MONAT"""
    return "T_" + name[4:].upper()


def col_const(name):
    return "COL_" + name
