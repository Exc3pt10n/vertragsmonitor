"""Prueft die Golden Files (tests/golden/*.csv): jede Zeile hat so viele Felder wie die Kopfzeile.

Ein unmaskiertes Semikolon in einem Wert (z. B. "Name; Name") verschiebt sonst die Felder, und der
VBA-Test vergleicht gegen einen abgeschnittenen Wert (Windows-Test 01.12.2026).
"""
import csv
import glob
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main():
    errs = 0
    files = sorted(glob.glob(os.path.join(ROOT, "tests", "golden", "*.csv")))
    for f in files:
        with open(f, encoding="utf-8", newline="") as fh:
            rows = list(csv.reader(fh, delimiter=";"))
        for i, r in enumerate(rows[1:], 2):
            if len(r) != len(rows[0]):
                print("FEHLER %s:%d: %d Felder statt %d" % (os.path.relpath(f, ROOT), i, len(r), len(rows[0])))
                errs += 1
    if errs:
        return 1
    print("OK: %d Golden Files mit gleichmaessiger Feldzahl" % len(files))
    return 0


if __name__ == "__main__":
    sys.exit(main())
