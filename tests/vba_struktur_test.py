"""Statische Prüfung der VBA-Module (src/**/*.bas, *.frm, *.doccls, *.cls).

Prüft, dass Deklarationen auf Modulebene (Const, Dim, Private/Public/Global
Variablen, Declare, Type, Enum, Option, Implements) im Deklarationsteil oben
stehen, also vor der ersten Sub/Function/Property. Steht so eine Zeile zwischen
Prozeduren, meldet der VBA-Editor beim Kompilieren einen Fehler.
Außerdem: keine Variable/Prozedur mit dem Namen einer VBA-Funktion (z. B. mId = Mid).

Aufruf:  python tests/vba_struktur_test.py
"""
import glob
import os
import re
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PROC_START = re.compile(r"^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w", re.I)
PROC_END = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\b", re.I)
DEKL = re.compile(r"^\s*(?:(?:Public|Private|Global)\s+(?:Const|Declare|Type|Enum|WithEvents\s+)?|Const\s|Dim\s|Declare\s|Type\s|Enum\s|Option\s|Implements\s)", re.I)


# VBA-Funktionen und -Anweisungen. Eine Variable oder Prozedur gleichen Namens
# (VBA unterscheidet Groß-/Kleinschreibung nicht, z. B. mId = Mid) verdeckt sie,
# der Editor meldet dann beim Kompilieren z. B. "Erwartet: Datenfeld".
VBA_NAMEN = {n.lower() for n in """Abs Array Asc AscB AscW Atn CBool CByte CCur CDate CDbl CDec Choose Chr ChrB ChrW
CInt CLng CSng CStr CurDir CVar CVErr Date DateAdd DateDiff DatePart DateSerial DateValue Day Dir DoEvents
Environ EOF Error Exp FileAttr FileDateTime FileLen Filter Fix Format FreeFile GetAttr GetObject Hex Hour IIf
Input InputB InputBox InStr InStrB InStrRev Int IsArray IsDate IsEmpty IsError IsMissing IsNull IsNumeric
IsObject Join LBound LCase Left LeftB Len LenB Loc LOF Log LTrim Mid MidB Minute Month MonthName MsgBox Now
Oct Replace RGB Right RightB Rnd Round RTrim Second Seek Sgn Shell Sin Space Split Sqr Str StrComp StrConv
String StrReverse Switch Tab Tan Time Timer TimeSerial TimeValue Trim TypeName UBound UCase Val VarType
Weekday Year Kill FileCopy MkDir RmDir ChDir Randomize CreateObject""".split()}
DEKL_NAME = re.compile(r"\b(?:Dim|Private|Public|Global|Static|Const|Sub|Function|Get|Let)\s+(?:Const\s+|WithEvents\s+)?(\w+)", re.I)
WEITERE_NAMEN = re.compile(r",\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)\s*(?:\(\))?\s+As\b", re.I)
PARAM_NAME = re.compile(r"\(\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)\s*(?:\(\))?\s+As\b", re.I)


def namenskonflikte(pfad):
    fehler = []
    for nr, z in logische_zeilen(lesen(pfad)):
        code = z.split("'", 1)[0] if not z.lstrip().startswith("'") else ""
        if not code.strip() or code.lstrip().startswith("Attribute "):
            continue
        namen = DEKL_NAME.findall(code) + WEITERE_NAMEN.findall(code) + PARAM_NAME.findall(code)
        for n in namen:
            if n.lower() in VBA_NAMEN:
                fehler.append(f"{os.path.relpath(pfad, ROOT)}:{nr}: Name '{n}' verdeckt die VBA-Funktion {n}: {code.strip()[:80]}")
    return fehler


PROC_NAME = re.compile(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Function|Sub|Property\s+Get)\s+(\w+)", re.I | re.M)
LOKAL_NAME = re.compile(r"\b(?:Dim|Static)\s+(.+)$", re.I)


def verdeckte_prozeduren(pfad):
    """Lokale Variable mit dem Namen einer Prozedur desselben Moduls (VBA unterscheidet
    keine Groß-/Kleinschreibung): z. B. Dim zeilen As Collection, dann Set zeilen = Zeilen(...)
    ruft nicht die Funktion auf, sondern die leere Variable (Laufzeitfehler 91, TXT2E 1.27.4)."""
    text = lesen(pfad)
    procs = {n.lower() for n in PROC_NAME.findall(text)}
    fehler = []
    for nr, z in logische_zeilen(text):
        code = z.split("'", 1)[0] if not z.lstrip().startswith("'") else ""
        m = LOKAL_NAME.search(code)
        if not m:
            continue
        for teil in m.group(1).split(","):
            n = re.match(r"\s*(\w+)", teil)
            if n and n.group(1).lower() in procs:
                fehler.append(f"{os.path.relpath(pfad, ROOT)}:{nr}: lokale Variable '{n.group(1)}' verdeckt die Prozedur {n.group(1)} im selben Modul")
    return fehler


def lesen(pfad):
    roh = open(pfad, "rb").read()
    try:
        return roh.decode("utf-8")
    except UnicodeDecodeError:
        return roh.decode("cp1252")


def logische_zeilen(text):
    """Fortsetzungszeilen ( _) zusammenfassen; Nummer der ersten Zeile behalten."""
    erg, puffer, start = [], "", None
    for nr, z in enumerate(text.replace("\r\n", "\n").split("\n"), 1):
        if start is None:
            start = nr
        puffer += z
        if re.search(r"\s_\s*$", z):
            puffer = puffer.rstrip()[:-1] + " "
            continue
        erg.append((start, puffer))
        puffer, start = "", None
    return erg


def klammern(pfad):
    """Runde Klammern je logischer Zeile ausgeglichen (Syntaxfehler XL2E 1.43.0)."""
    fehler = []
    for nr, z in logische_zeilen(lesen(pfad)):
        code = re.sub(r'"[^"]*"', '""', z)
        code = code.split("'", 1)[0]
        if code.count("(") != code.count(")"):
            fehler.append(f"{os.path.relpath(pfad, ROOT)}:{nr}: Klammern nicht ausgeglichen: {z.strip()[:80]}")
    return fehler

NACH_STRING_WORT = {"then", "else", "and", "or", "xor", "not", "like", "to", "step", "is", "mod", "eqv", "imp", "for", "alias", "as"}


def zeichenketten(pfad):
    """Zeichenketten sauber abgeschlossen; Anführungszeichen im Text müssen verdoppelt sein.
    Nach dem Ende einer Zeichenkette darf nur ein Operator, Trennzeichen, Kommentar oder
    Schlüsselwort folgen (Syntaxfehler PDF2E 1.57.6: "... ("Aktion Eigenbier ...") ...")."""
    fehler = []
    for nr, z in logische_zeilen(lesen(pfad)):
        i, n, problem = 0, len(z), None
        while i < n and problem is None:
            c = z[i]
            if c == "'":
                break
            if c != '"':
                i += 1
                continue
            i += 1
            while True:                      # in der Zeichenkette
                if i >= n:
                    problem = "Zeichenkette nicht abgeschlossen"
                    break
                if z[i] == '"':
                    if i + 1 < n and z[i + 1] == '"':
                        i += 2
                        continue
                    i += 1
                    break
                i += 1
            if problem:
                break
            rest = z[i:].lstrip()
            if not rest or rest[0] in "&,):+=<>;'-*/_":
                continue
            if rest[0] == "(" and re.search(r"\bDeclare\b", z):     # Lib "user32" (ByVal ...)
                continue
            wort = re.match(r"[A-Za-z]+", rest)
            if wort and wort.group(0).lower() in NACH_STRING_WORT:
                continue
            problem = "nach einer Zeichenkette folgt Text (inneres Anführungszeichen nicht verdoppelt?)"
        if problem:
            fehler.append(f"{os.path.relpath(pfad, ROOT)}:{nr}: {problem}: {z.strip()[:80]}")
    return fehler


def pruefe(pfad):
    fehler = []
    in_proc = False
    erste_proc = None
    in_typ = False
    for nr, z in logische_zeilen(lesen(pfad)):
        code = z.split("'", 1)[0] if not z.lstrip().startswith("'") else ""
        if not code.strip() or code.lstrip().startswith("Attribute "):
            continue
        if in_proc:
            if PROC_END.match(code):
                in_proc = False
            continue
        if in_typ:
            if re.match(r"^\s*End\s+(?:Type|Enum)\b", code, re.I):
                in_typ = False
            continue
        if PROC_START.match(code):
            in_proc = True
            erste_proc = erste_proc or nr
            continue
        if DEKL.match(code):
            if re.match(r"^\s*(?:(?:Public|Private)\s+)?(?:Type|Enum)\s", code, re.I):
                in_typ = True
            if erste_proc:
                fehler.append(f"{os.path.relpath(pfad, ROOT)}:{nr}: Deklaration nach der ersten Prozedur (Zeile {erste_proc}): {code.strip()[:80]}")
    return fehler


if __name__ == "__main__":
    dateien = sorted(glob.glob(os.path.join(ROOT, "src", "**", "*.bas"), recursive=True)
                     + glob.glob(os.path.join(ROOT, "src", "**", "*.frm"), recursive=True)
                     + glob.glob(os.path.join(ROOT, "src", "**", "*.doccls"), recursive=True)
                     + glob.glob(os.path.join(ROOT, "src", "**", "*.cls"), recursive=True))
    alle = [f for d in dateien for f in pruefe(d) + namenskonflikte(d) + klammern(d) + zeichenketten(d) + verdeckte_prozeduren(d)]
    for f in alle:
        print("FEHLER  " + f)
    print(("OK    " if not alle else "FEHLER") + f"  {len(dateien)} VBA-Dateien geprüft")
    sys.exit(1 if alle else 0)
