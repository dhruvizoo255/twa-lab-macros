#!/usr/bin/env python3
"""Static checks for the CST macros (no CST needed).

Catches the mistakes that stop a macro before it even starts:
  * reserved words used as names (VBA ignores case: 'Imp', 'aS' = 'As', ...)
  * a Dim in the middle of a procedure (CST's Basic wants all Dims at the top)
  * duplicate declarations / names that clash with a procedure
  * not exactly one 'Sub Main', unbalanced If/End If, non-CRLF line endings

Usage:  python tools/check_macros.py            (checks macros/ and macros/alt/)
        python tools/check_macros.py file.mcr   (checks given files)
Exit code 1 if anything is found.
"""
import glob
import os
import re
import sys

RESERVED = set("""
abs and any as base binary boolean byref byte byval call case cdbl cint clng const csng cstr currency
date decimal declare dim do double each else elseif empty end enum eqv erase error event exit explicit
false for friend function get global gosub goto if imp implements in input integer is let lib like load
lock long loop lset me mod new next not nothing null object on open option optional or output paramarray
preserve print private property public put raiseevent randomize redim rem resume return rset seek select
set single static step stop string sub then time to true type typeof unload until variant wend while with
withevents write xor len mid left right line width name text compare module class append random access
shared lenb midb
""".split())


def code_of(line):
    """Strip string literals and comments."""
    line = re.sub(r'"[^"]*"', '""', line)
    return re.sub(r"'.*$", "", line).rstrip("\r")


def check(path):
    problems = []
    raw = open(path, "rb").read()
    bare_lf = raw.count(b"\n") - raw.count(b"\r\n")
    if bare_lf:
        problems.append("%d line(s) without CRLF" % bare_lf)
    lines = raw.decode("latin-1").split("\n")

    procs = set()
    for ln in lines:
        m = re.match(r"\s*(?:Public\s+|Private\s+)?(?:Sub|Function)\s+(\w+)", code_of(ln))
        if m:
            procs.add(m.group(1).lower())
    n_main = sum(1 for ln in lines if re.match(r"\s*Sub\s+Main\b", code_of(ln), re.I))
    if n_main != 1:
        problems.append("expected exactly one 'Sub Main', found %d" % n_main)

    cur = None
    names = {}
    seen_code = False
    if_open = 0
    for i, ln in enumerate(lines, 1):
        c = code_of(ln)
        m = re.match(r"\s*(?:Public\s+|Private\s+)?(Sub|Function)\s+(\w+)\s*(?:\((.*)\))?", c, re.I)
        if m:
            cur, seen_code, names, if_open = m.group(2), False, {}, 0
            if cur.lower() in RESERVED:
                problems.append("%d: procedure name '%s' is a reserved word" % (i, cur))
            for p in (m.group(3) or "").split(","):
                pm = re.match(r"\s*(?:ByVal\s+|ByRef\s+|Optional\s+)*(\w+)", p)
                if pm:
                    n = pm.group(1).lower()
                    if n in RESERVED:
                        problems.append("%d: parameter '%s' is a reserved word" % (i, pm.group(1)))
                    if n in procs:
                        problems.append("%d: parameter '%s' clashes with a procedure name" % (i, pm.group(1)))
                    if n in names:
                        problems.append("%d: duplicate parameter '%s'" % (i, pm.group(1)))
                    names[n] = i
            continue
        if re.match(r"\s*End\s+(Sub|Function)", c, re.I):
            if if_open:
                problems.append("%d: unbalanced If/End If in %s" % (i, cur))
            cur = None
            continue
        if cur is None:
            continue
        if re.match(r"\s*If\b.*\bThen\s*$", c, re.I):
            if_open += 1
        if re.match(r"\s*End\s+If\b", c, re.I):
            if_open -= 1
        d = re.match(r"\s*Dim\s+(.*)", c, re.I)
        if d:
            if seen_code:
                problems.append("%d: Dim in the middle of %s (move it to the top)" % (i, cur))
            for p in d.group(1).split(","):
                pm = re.match(r"\s*(\w+)", p)
                if not pm:
                    continue
                n = pm.group(1).lower()
                if n in RESERVED:
                    problems.append("%d: variable '%s' is a reserved word" % (i, pm.group(1)))
                if n in procs:
                    problems.append("%d: variable '%s' clashes with a procedure name" % (i, pm.group(1)))
                if n in names:
                    problems.append("%d: '%s' declared twice in %s" % (i, pm.group(1), cur))
                names[n] = i
        elif c.strip():
            seen_code = True
    return problems


def main(argv):
    root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
    files = argv or sorted(glob.glob(os.path.join(root, "macros", "*.mcr")) +
                           glob.glob(os.path.join(root, "macros", "alt", "*.mcr")))
    bad = 0
    for f in files:
        probs = check(f)
        name = os.path.relpath(f)
        if probs:
            bad += 1
            print("FAIL " + name)
            for p in probs:
                print("     " + p)
        else:
            print("ok   " + name)
    print("\n%d file(s) checked, %d with problems" % (len(files), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
