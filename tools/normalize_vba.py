"""Setzt in allen VBA-Quelltexten CRLF-Zeilenenden und eine abschliessende Leerzeile.

Aufruf: python3 tools/normalize_vba.py
"""
import glob
import os

from lint_vba import PATTERNS
from schema_lib import ROOT

changed = 0
for pat in PATTERNS:
    for path in glob.glob(os.path.join(ROOT, pat), recursive=True):
        raw = open(path, "rb").read()
        new = raw.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
        if not new.endswith(b"\r\n"):
            new += b"\r\n"
        if new != raw:
            open(path, "wb").write(new)
            changed += 1
            print("normalisiert:", os.path.relpath(path, ROOT))
print("%d Datei(en) angepasst" % changed)
