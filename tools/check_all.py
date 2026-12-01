"""Fuehrt alle Pruefungen aus. Aufruf: python3 tools/check_all.py"""
import subprocess
import sys
import os

HERE = os.path.dirname(os.path.abspath(__file__))
steps = [["gen_modschema.py", "--check"], ["check_schema.py"], ["check_export_headers.py"], ["lint_vba.py"], ["reference_calendar.py", "--check"], ["reference_import_flm.py", "--check"], ["reference_cats.py", "--check"], ["reference_calc.py", "--check"], ["reference_ampel.py", "--check"], ["reference_listen.py", "--check"], ["reference_dashboard.py", "--check"], ["reference_saison.py", "--check"], ["check_golden.py"]]
rc = 0
for st in steps:
    print("== %s" % " ".join(st))
    r = subprocess.run([sys.executable, os.path.join(HERE, st[0])] + st[1:])
    rc = rc or r.returncode
print("== GESAMT: %s" % ("OK" if rc == 0 else "FEHLER"))
sys.exit(rc)
