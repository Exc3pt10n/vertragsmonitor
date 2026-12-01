"""Erzeugt Testdateien fuer die VBA-Tests (tests/data).

  csv_utf8.csv  UTF-8 mit BOM, Semikolon, Anfuehrungszeichen, Umbruch im Feld, Umlaute
  csv_ansi.csv  gleicher Inhalt in Windows-1252 ohne BOM
  sample.xlsx   Titelzeile, Kopfzeile in Zeile 3, Text mit fuehrenden Nullen, Datum, Zahl
                (benoetigt openpyxl; ohne openpyxl wird die Datei uebersprungen)

Aufruf: python3 tools/gen_testdata.py
"""
import datetime as dt
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "tests", "data")

CSV = (
    "PERNR;NAME;DATUM;STUNDEN;KONTIERUNG\r\n"
    '"00012345";"Müller, Jörg";01.12.2026;7,50;P-4711-01\r\n'
    '00012346;"Text mit ""Anführung""";2.12.2026;1.234,5;P-4711-02\r\n'
    '00012347;"Zeile mit\r\nUmbruch";20261203;8,00-;\r\n'
)


def write_crc_golden():
    """tests/golden/dateien.csv: CRC32 der Testdateien und eines Prueftextes (UTF-16LE wie in VBA)."""
    import zlib
    lines = ["NAME;CRC32"]
    for name in ("csv_utf8.csv", "csv_ansi.csv"):
        data = open(os.path.join(DATA, name), "rb").read()
        lines.append("%s;%08X" % (name, zlib.crc32(data) & 0xFFFFFFFF))
    lines.append("TEXT:123456789;%08X" % (zlib.crc32("123456789".encode("utf-16-le")) & 0xFFFFFFFF))
    golden = os.path.join(ROOT, "tests", "golden")
    os.makedirs(golden, exist_ok=True)
    with open(os.path.join(golden, "dateien.csv"), "w", encoding="utf-8", newline="") as f:
        f.write("\n".join(lines) + "\n")


def write_flm(openpyxl):
    """tests/data/flm_sample.xlsx aus tools/testdata_flm.py (Datum als Excel-Datum, Zahlen als Zahl)."""
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import testdata_flm as T
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for r in T.TITLE_ROWS:
        ws.append(r)
    ws.append(T.HEADERS)
    for r in T.ROWS:
        ws.append(r)
    for row in ws.iter_rows(min_row=T.HEADER_EXCEL_ROW + 1):
        for c in row:
            if isinstance(c.value, dt.datetime):
                c.number_format = "DD.MM.YYYY"
            elif isinstance(c.value, str) and c.value.isdigit():
                c.number_format = "@"
    wb.properties.created = dt.datetime(2026, 1, 1)
    wb.properties.modified = dt.datetime(2026, 1, 1)
    wb.save(os.path.join(DATA, "flm_sample.xlsx"))


def write_stamm_csv(prefix, stamm):
    """tests/data/<prefix>_<tabelle>.csv: Kopf = Spaltennamen, Datum ISO, Zahl mit Punkt, BOOL TRUE/FALSE"""
    for name, recs in stamm.items():
        cols = []
        for r in recs:
            for k in r:
                if k not in cols:
                    cols.append(k)
        lines = [";".join(cols)]
        for r in recs:
            vals = []
            for c in cols:
                v = r.get(c)
                if v is None:
                    vals.append("")
                elif isinstance(v, bool):
                    vals.append("TRUE" if v else "FALSE")
                elif isinstance(v, dt.date):
                    vals.append(v.isoformat())
                else:
                    vals.append(str(v))
            lines.append(";".join(vals))
        with open(os.path.join(DATA, "%s_%s.csv" % (prefix, name)), "w", encoding="utf-8", newline="") as f:
            f.write("\n".join(lines) + "\n")


def write_calc():
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import testdata_calc as T
    write_stamm_csv("calc", T.STAMM)


def write_cats(openpyxl):
    """tests/data/cats_sample.xlsx und cats_<tabelle>.csv (Stammdaten) aus tools/testdata_cats.py"""
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import testdata_cats as T
    write_stamm_csv("cats", T.STAMM)
    for name, rows in (("cats_sample.xlsx", T.ROWS), ("cats_handtest.xlsx", T.HANDTEST_ROWS)):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        for r in T.TITLE_ROWS:
            ws.append(r)
        ws.append(T.HEADERS)
        for r in rows:
            ws.append([dt.datetime(v.year, v.month, v.day) if isinstance(v, dt.date) else v for v in r])
        for row in ws.iter_rows(min_row=T.HEADER_EXCEL_ROW + 1):
            for c in row:
                if isinstance(c.value, dt.datetime):
                    c.number_format = "DD.MM.YYYY"
                elif isinstance(c.value, str) and c.value.isdigit():
                    c.number_format = "@"
        wb.properties.created = dt.datetime(2026, 1, 1)
        wb.properties.modified = dt.datetime(2026, 1, 1)
        wb.save(os.path.join(DATA, name))


def main():
    os.makedirs(DATA, exist_ok=True)
    with open(os.path.join(DATA, "csv_utf8.csv"), "wb") as f:
        f.write(b"\xef\xbb\xbf" + CSV.encode("utf-8"))
    with open(os.path.join(DATA, "csv_ansi.csv"), "wb") as f:
        f.write(CSV.encode("cp1252"))
    write_crc_golden()
    write_calc()
    try:
        import openpyxl
    except ImportError:
        print("openpyxl fehlt - sample.xlsx nicht erzeugt")
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daten"
    ws["A1"] = "Testexport"
    ws.append([])
    ws.append(["PERNR", "DATUM", "STUNDEN"])
    ws.append(["00012345", dt.datetime(2026, 12, 1), 7.5])
    ws.append([12346, dt.datetime(2026, 12, 2), 8])
    ws["B4"].number_format = "DD.MM.YYYY"
    ws["B5"].number_format = "DD.MM.YYYY"
    # feste Metadaten, damit die Datei reproduzierbar bleibt
    wb.properties.created = dt.datetime(2026, 1, 1)
    wb.properties.modified = dt.datetime(2026, 1, 1)
    wb.save(os.path.join(DATA, "sample.xlsx"))
    write_flm(openpyxl)
    write_cats(openpyxl)
    print("Testdaten geschrieben nach tests/data")


if __name__ == "__main__":
    main()
