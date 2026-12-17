"""Jede Einstellung der Vorlage (vorlage/build_xlsx.py) steht in
modDaten.CodeEinstellungen mit demselben Vorgabewert (Pfade leer), damit das
Programm fehlende Zeilen selbst anlegt (Updates nur per Codeimport)."""
import os, re, runpy, sys, tempfile
ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
PFAD = {"Eingangsordner", "Ausgabeordner", "pdftotext-Pfad"}
fehler = 0
for prod in ["pdf2e", "xl2e", "txt2e"]:
    src = open(os.path.join(ROOT, "src", prod, "modDaten.bas"), encoding="cp1252").read()
    f = src[src.index("Private Function CodeEinstellungen()"):]
    f = f[:f.index("End Function")]
    code = {}
    for zeile in f.splitlines():
        m = re.search(r'(?:If (.+?) Then )?EinstellungMerken c, "((?:[^"]|"")*)", "((?:[^"]|"")*)", ', zeile)
        if not m: continue
        if m.group(1) and ('t = "%s"' % prod) not in m.group(1): continue
        code[m.group(2).replace('""', '"')] = m.group(3).replace('""', '"')
    argv = sys.argv
    sys.argv = ["x", os.path.join(tempfile.mkdtemp(), prod + ".xlsx"), prod]
    g = runpy.run_path(os.path.join(ROOT, "vorlage", "build_xlsx.py"))
    sys.argv = argv
    for a, b, _ in g["EINST"]:
        soll = "" if a in PFAD else b
        if a not in code:
            print("FEHLER", prod, "fehlt in CodeEinstellungen:", a); fehler += 1
        elif code[a] != soll:
            print("FEHLER", prod, a, "Code", repr(code[a]), "Vorlage", repr(soll)); fehler += 1
print("OK  Einstellungen der Vorlage im Code" if not fehler else "%d Fehler" % fehler)
sys.exit(1 if fehler else 0)
