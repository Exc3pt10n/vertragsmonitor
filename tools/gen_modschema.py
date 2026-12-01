"""Erzeugt src/modules/modSchema.bas aus schema/*.csv.

Aufruf:  python3 tools/gen_modschema.py          -> Datei schreiben
         python3 tools/gen_modschema.py --check  -> nur pruefen, ob Datei aktuell ist (Exitcode 1 wenn nicht)
"""
import os
import sys

from schema_lib import ROOT, load_schema, table_const, col_const

TARGET = os.path.join(ROOT, "src", "modules", "modSchema.bas")


def split_case(w, const, func, items, chunk=600):
    """Case-Zweig, der eine Liste per Split liefert; lange Listen werden auf mehrere Zeilen verteilt
    (VBA erlaubt max. 1023 Zeichen je Zeile)."""
    parts, cur = [], ""
    for it in items:
        if cur and len(cur) + len(it) + 1 > chunk:
            parts.append(cur)
            cur = it
        else:
            cur = it if not cur else cur + "," + it
    parts.append(cur)
    if len(parts) == 1:
        w('        Case %s: %s = Split("%s", ",")' % (const, func, parts[0]))
        return
    w("        Case %s" % const)
    w('            s = "%s"' % parts[0])
    for p in parts[1:]:
        w('            s = s & ",%s"' % p)
    w('            %s = Split(s, ",")' % func)


def generate():
    s = load_schema()
    out = []
    w = out.append
    w('Attribute VB_Name = "modSchema"')
    w("'==============================================================================")
    w("' modSchema - GENERIERT aus schema/*.csv durch tools/gen_modschema.py")
    w("' NICHT VON HAND BEARBEITEN. Aenderungen in schema/columns.csv bzw. sheets.csv.")
    w("'==============================================================================")
    w("Option Explicit")
    w("")
    w("Public Const SCHEMA_VERSION As Long = %d" % s["version"])
    w("")
    w("' --- Tabellen ---")
    for name in s["tables"]:
        w('Public Const %s As String = "%s"' % (table_const(name), name))
    w("")
    w("' --- Spalten (tabellenuebergreifend eindeutig nach Name) ---")
    seen = []
    for c in s["columns"]:
        if c["SPALTE"] not in seen:
            seen.append(c["SPALTE"])
    for name in sorted(seen):
        w('Public Const %s As String = "%s"' % (col_const(name), name))
    w("")
    w("' Liste aller Tabellennamen")
    w("Public Function AllTables() As Variant")
    w('    AllTables = Split("%s", ",")' % ",".join(s["tables"].keys()))
    w("End Function")
    w("")
    w("' Blattname einer Tabelle")
    w("Public Function TableSheet(ByVal tableName As String) As String")
    w("    Select Case tableName")
    for name, t in s["tables"].items():
        w('        Case %s: TableSheet = "%s"' % (table_const(name), t["sheet"]))
    w('        Case Else: TableSheet = ""')
    w("    End Select")
    w("End Function")
    w("")
    w("' Spaltennamen einer Tabelle in Schema-Reihenfolge")
    w("Public Function TableColumns(ByVal tableName As String) As Variant")
    w("    Dim s As String")
    w("    Select Case tableName")
    for name, t in s["tables"].items():
        split_case(w, table_const(name), "TableColumns", [c["SPALTE"] for c in t["columns"]])
    w("        Case Else: TableColumns = Array()")
    w("    End Select")
    w("End Function")
    w("")
    w("' Metadaten je Spalte: ""SPALTE:TYP:PFLICHT:QUELLE"" (QUELLE S=SAP, E=Excel, C=berechnet, Y=System)")
    w("Public Function TableColumnMeta(ByVal tableName As String) As Variant")
    w("    Dim s As String")
    w("    Select Case tableName")
    for name, t in s["tables"].items():
        split_case(w, table_const(name), "TableColumnMeta",
                   ["%s:%s:%s:%s" % (c["SPALTE"], c["TYP"], c["PFLICHT"], c["QUELLE"]) for c in t["columns"]])
    w("        Case Else: TableColumnMeta = Array()")
    w("    End Select")
    w("End Function")
    w("")
    w("' Schluesselspalten einer Tabelle (leer, wenn ohne Schluessel)")
    w("Public Function TableKeyColumns(ByVal tableName As String) As Variant")
    w("    Select Case tableName")
    for name, t in s["tables"].items():
        keys = [c["SPALTE"] for c in t["columns"] if c["SCHLUESSEL"] == "1"]
        if keys:
            w('        Case %s: TableKeyColumns = Split("%s", ",")' % (table_const(name), ",".join(keys)))
    w("        Case Else: TableKeyColumns = Array()")
    w("    End Select")
    w("End Function")
    w("")
    return "\r\n".join(out)


def main():
    content = generate()
    data = content.encode("ascii")
    if "--check" in sys.argv:
        current = open(TARGET, "rb").read() if os.path.exists(TARGET) else b""
        if current != data:
            print("FEHLER: src/modules/modSchema.bas ist nicht aktuell -> python3 tools/gen_modschema.py ausfuehren")
            return 1
        print("OK: modSchema.bas ist aktuell")
        return 0
    os.makedirs(os.path.dirname(TARGET), exist_ok=True)
    with open(TARGET, "wb") as f:
        f.write(data)
    print("geschrieben:", os.path.relpath(TARGET, ROOT))
    return 0


if __name__ == "__main__":
    sys.exit(main())
