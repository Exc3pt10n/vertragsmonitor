"""Statische Pruefungen fuer VBA-Quelltexte.

Aufruf: python3 tools/lint_vba.py   (Exitcode 1 bei Fehlern)
Ausnahme fuer eine Zeile: Kommentar  ' lint:allow
"""
import glob
import os
import re
import sys

from schema_lib import ROOT

PATTERNS = ["src/**/*.bas", "src/**/*.cls", "build/*.bas", "tools/smoketest/*.bas", "tests/vba/*.bas"]
FORBIDDEN = [
    (r"\.Select\b", "Select vermeiden"),
    (r"\.Activate\b", "Activate vermeiden"),
    (r"\bActiveSheet\b", "ActiveSheet vermeiden"),
    (r"\bActiveWorkbook\b", "ActiveWorkbook vermeiden (ThisWorkbook verwenden)"),
    (r"\bSelection\b", "Selection vermeiden"),
    (r"^\s*Stop\b", "Stop-Anweisung entfernen"),
]
MAX_LINE = 1023
MAX_CONT = 24


def strip_code(line):
    """Entfernt String-Literale und Kommentare aus einer Codezeile."""
    out, in_str = [], False
    i = 0
    while i < len(line):
        ch = line[i]
        if in_str:
            if ch == '"':
                if i + 1 < len(line) and line[i + 1] == '"':
                    i += 1
                else:
                    in_str = False
            i += 1
            continue
        if ch == '"':
            in_str = True
            out.append('""')
        elif ch == "'":
            break
        else:
            out.append(ch)
        i += 1
    code = "".join(out)
    if re.match(r"\s*Rem\b", code):
        return ""
    return code


def lint(path):
    errs = []
    rel = os.path.relpath(path, ROOT)
    raw = open(path, "rb").read()
    try:
        text = raw.decode("ascii")
    except UnicodeDecodeError as e:
        return ["%s: Nicht-ASCII-Zeichen an Byte %d (Umlaute nur in schema/seeds/texte.csv)" % (rel, e.start)]
    if b"\n" in raw.replace(b"\r\n", b""):
        errs.append("%s: Zeilenenden muessen CRLF sein (python3 tools/normalize_vba.py)" % rel)
    lines = text.replace("\r\n", "\n").split("\n")
    stem = os.path.splitext(os.path.basename(path))[0]
    is_cls = path.endswith(".cls")
    start = 0
    if is_cls:
        if not lines[0].startswith("VERSION 1.0 CLASS"):
            errs.append("%s: Klassen-Header 'VERSION 1.0 CLASS' fehlt" % rel)
    name_lines = [l for l in lines[:12] if l.startswith("Attribute VB_Name")]
    if not name_lines:
        errs.append("%s: 'Attribute VB_Name' fehlt" % rel)
    elif name_lines[0] != 'Attribute VB_Name = "%s"' % stem:
        errs.append("%s: VB_Name passt nicht zum Dateinamen (%s)" % (rel, name_lines[0]))
    if not any(l.strip() == "Option Explicit" for l in lines):
        errs.append("%s: 'Option Explicit' fehlt" % rel)
    cont = 0
    for n, line in enumerate(lines, 1):
        if len(line) > MAX_LINE:
            errs.append("%s:%d: Zeile laenger als %d Zeichen" % (rel, n, MAX_LINE))
        if line.rstrip().endswith(" _"):
            cont += 1
            if cont > MAX_CONT:
                errs.append("%s:%d: mehr als %d Zeilenfortsetzungen" % (rel, n, MAX_CONT))
        else:
            cont = 0
        if "lint:allow" in line:
            continue
        code = strip_code(line)
        for pat, msg in FORBIDDEN:
            if re.search(pat, code, re.IGNORECASE):
                errs.append("%s:%d: %s" % (rel, n, msg))
    # Namenskollision: Variable/Parameter heisst wie eine Prozedur im selben Modul (VBA ist case-insensitiv)
    procs = {m.lower(): m for m in re.findall(
        r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)",
        "\n".join(strip_code(l) for l in lines), re.M | re.I)}
    # Doppelte Deklaration in einer Prozedur (z. B. "s As Variant" und "S As Date") - VBA: "Mehrfachdeklaration"
    scope = {}
    for n, line in enumerate(lines, 1):
        code = strip_code(line)
        if re.match(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w+",
                    code, re.I):
            scope = {}
            m = re.search(r"\((.*)\)", code)
            if m:
                for part in m.group(1).split(","):
                    toks = [t for t in re.split(r"[\s(]", part.strip()) if t and t.lower() not in
                            ("optional", "byval", "byref", "paramarray")]
                    if toks:
                        scope[toks[0].lower()] = toks[0]
            continue
        if re.match(r"^\s*End\s+(Sub|Function|Property)\b", code, re.I):
            scope = {}
            continue
        m = re.match(r"^\s*(?:Dim|Static)\s+(.*)", code, re.I)
        if m:
            for part in m.group(1).split(","):
                nm = re.split(r"[\s(]", part.strip())[0]
                if not nm:
                    continue
                if nm.lower() in scope:
                    errs.append("%s:%d: '%s' ist in dieser Prozedur schon als '%s' deklariert (Gross-/Kleinschreibung "
                                "zaehlt in VBA nicht)" % (rel, n, nm, scope[nm.lower()]))
                else:
                    scope[nm.lower()] = nm
    # logische Zeilen: Fortsetzungen mit " _" zusammenfassen (mehrzeilige Prozedurkoepfe)
    logical, buf, start = [], "", 0
    for n, line in enumerate(lines, 1):
        code = strip_code(line)
        if not buf:
            start = n
        if code.rstrip().endswith(" _"):
            buf += code.rstrip()[:-2] + " "
            continue
        logical.append((start, buf + code))
        buf = ""
    for n, code in logical:
        names = []
        m = re.match(r"^\s*(?:Dim|Static|Private|Public)\s+(?!Sub\b|Function\b|Property\b|Const\b|Enum\b|Type\b|Declare\b)(.*)", code, re.I)
        if m:
            names += [re.split(r"[\s(]", part.strip())[0] for part in m.group(1).split(",") if part.strip()]
        m = re.match(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w+\s*\((.*)\)", code, re.I)
        if m:
            for part in m.group(1).split(","):
                toks = [t for t in re.split(r"[\s(]", part.strip()) if t and t.lower() not in
                        ("optional", "byval", "byref", "paramarray")]
                if toks:
                    names.append(toks[0])
        for nm in names:
            if nm.lower() in VBA_BUILTINS:
                errs.append("%s:%d: '%s' verdeckt die VBA-Funktion '%s' (z. B. mId -> Mid$ kompiliert nicht)"
                            % (rel, n, nm, nm))
            if nm.lower() in procs and nm != "":
                errs.append("%s:%d: '%s' verdeckt Prozedur '%s' (VBA unterscheidet keine Gross-/Kleinschreibung)"
                            % (rel, n, nm, procs[nm.lower()]))
    # Bloecke grob pruefen
    joined = "\n".join(strip_code(l) for l in lines)
    for opener, closer in (("Sub", "End Sub"), ("Function", "End Function")):
        o = len(re.findall(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?%s\s+\w+" % opener, joined, re.M | re.I))
        c = len(re.findall(r"^\s*%s\b" % closer, joined, re.M | re.I))
        if o != c:
            errs.append("%s: %d x '%s' aber %d x '%s'" % (rel, o, opener, c, closer))
    return errs


# Eingebaute VBA-Funktionen, die als Variablen-/Parametername den Aufruf der Funktion im Modul brechen
VBA_BUILTINS = {x.lower() for x in (
    "Mid", "Left", "Right", "Len", "Trim", "LTrim", "RTrim", "UCase", "LCase", "InStr", "InStrRev", "Replace",
    "Split", "Join", "Format", "Val", "Str", "CStr", "CLng", "CDbl", "CDate", "CBool", "CInt", "CVar",
    "Date", "Time", "Now", "Year", "Month", "Day", "Hour", "Minute", "Second", "Weekday", "DateSerial",
    "DateAdd", "DateDiff", "IsEmpty", "IsNull", "IsNumeric", "IsDate", "IsArray", "IsError", "IsObject",
    "Array", "UBound", "LBound", "Dir", "Abs", "Int", "Fix", "Round", "Sgn", "Chr", "ChrW", "Asc", "AscW",
    "Space", "String", "Hex", "Timer", "TypeName", "VarType", "IIf", "Choose", "Switch", "Error", "Filter",
    "Environ", "FileLen", "FileDateTime", "Kill", "MkDir", "Name", "Shell", "StrComp", "StrConv",
    "Rate", "PV", "FV", "NPV", "Pmt", "IPmt", "PPmt", "NPer", "IRR", "DDB", "SLN", "SYD", "Partition", "Input",
    "Exp", "Log", "Sqr", "Sin", "Cos", "Tan", "Atn", "Rnd", "Oct", "CurDir", "Erl", "Command",
    # reservierte Woerter/Operatoren (Syntaxfehler als Bezeichner, Windows-Test 01.12.2026: "imp")
    "Imp", "Eqv", "Xor", "Mod", "And", "Or", "Not", "Is", "Like", "Me", "New", "Nothing", "Empty", "Null",
    "Type", "Enum", "Get", "Let", "Set", "Call", "To", "Until", "Wend", "Resume", "Stop", "Option",
    "Print", "Open", "Close", "Lock", "Unlock", "Seek", "Write", "Put", "Width", "Erase", "ReDim",
    "Preserve", "Static", "Friend", "Event", "RaiseEvent", "Implements", "Declare", "Lib", "Alias", "Const",
    "Global", "Private", "Public", "Dim", "Exit", "GoTo", "GoSub", "Return", "With", "Select", "Case", "Else",
    "ElseIf", "End", "Next", "Loop", "Do", "While", "For", "Each", "In", "If", "Then", "Sub", "Function",
    "Property", "ByVal", "ByRef", "Optional", "ParamArray", "As", "TypeOf", "AddressOf", "On", "Error")}


def split_args(s):
    """Argumente auf oberster Klammerebene (s beginnt nach der oeffnenden Klammer bzw. dem Namen)."""
    args, depth, cur, in_str = [], 0, "", False
    for ch in s:
        if ch == '"':
            in_str = not in_str
        if not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                if depth == 0:
                    break
                depth -= 1
            elif ch == "," and depth == 0:
                args.append(cur)
                cur = ""
                continue
        cur += ch
    args.append(cur)
    return args


def lint_paramarray(files):
    """Array-Elemente (name(0), name(i)(1) ...) duerfen nicht direkt an ParamArray-Prozeduren gehen."""
    errs, names = [], set()
    texts = {f: open(f, "rb").read().decode("ascii", "replace").replace("\r\n", "\n") for f in files}
    for f, t in texts.items():
        for m in re.finditer(r"^\s*(?:Public|Private|Friend)?\s*(?:Sub|Function)\s+(\w+)\s*\(([^)]*ParamArray[^)]*)\)", t, re.M | re.I):
            names.add(m.group(1).lower())
    elem = re.compile(r"^\s*[a-z]\w*(\([^()]*\))+\s*$")
    # Funktionsergebnis indiziert, z. B. Split(s, "|")(0) - ebenfalls ein Array-Element
    elem2 = re.compile(r"^\s*\w+\([^()]*\)(\([^()]*\))+\s*$")
    for f, t in texts.items():
        rel = os.path.relpath(f, ROOT)
        joined = re.sub(r" _\n\s*", " ", t)
        for n, line in enumerate(joined.split("\n"), 1):
            code = re.sub(r"'.*", "", line)
            for m in re.finditer(r"\b(\w+)\s*(\(|\s)", code):
                if m.group(1).lower() not in names or re.match(r"\s*(Sub|Function)\b", code[:m.start()].split()[-1] if code[:m.start()].split() else "", re.I):
                    continue
                rest = code[m.end():] if m.group(2) == "(" else code[m.end() - 1:]
                for a in split_args(rest)[1:] if m.group(2) == "(" else split_args(rest):
                    if (elem.match(a) or elem2.match(a)) and not re.match(r"^\s*(CStr|CLng|CDbl|CDate|CBool|Trim|Format)", a, re.I):
                        errs.append("%s:%d: Array-Element %s direkt an ParamArray-Prozedur %s - vorher in Variable/CStr" % (rel, n, a.strip(), m.group(1)))
    return errs


def main():
    files = sorted({p for pat in PATTERNS for p in glob.glob(os.path.join(ROOT, pat), recursive=True)})
    errs = []
    for f in files:
        errs.extend(lint(f))
    errs.extend(lint_paramarray(files))
    if errs:
        print("\n".join("FEHLER " + e for e in errs))
        print("%d Fehler in %d Dateien" % (len(errs), len(files)))
        return 1
    print("OK: %d VBA-Dateien ohne Befund" % len(files))
    return 0


if __name__ == "__main__":
    sys.exit(main())
