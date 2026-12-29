"""Warnt, bevor eine VBA-Prozedur der 64-KB-Grenze nahekommt.

VBA übersetzt jede Prozedur in eigenen Code und bricht beim Kompilieren mit
"Prozedur zu groß" ab, wenn dieser 64 KB überschreitet. Die genaue Größe des
übersetzten Codes lässt sich außerhalb von Excel nicht messen; Zeichenketten
(z. B. die Texte in modProdukt.Versionen) zählen aber voll mit. Der Test misst
deshalb die Quelltextgröße je Prozedur ohne Kommentarzeilen und schlägt fehl ab
GRENZE Zeichen (Sicherheitsabstand), Warnung ab WARNUNG.

Abhilfe: Prozedur aufteilen (Beispiel: Versionen -> VersionenAelter).
Seit PDF2E 1.64.11 / XL2E 1.56.10 / TXT2E 1.36.11.
"""
import glob
import os
import re
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
WARNUNG = 32000
GRENZE = 40000
KOPF = re.compile(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)", re.I)
ENDE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.I)


def prozeduren(pfad):
    with open(pfad, encoding="cp1252", errors="replace") as f:
        name, groesse = None, 0
        for zeile in f:
            if name is None:
                m = KOPF.match(zeile)
                if m and not re.match(r"^\s*(Public|Private)?\s*Declare\b", zeile, re.I):
                    name, groesse = m.group(2), 0
                continue
            if ENDE.match(zeile):
                yield name, groesse
                name = None
                continue
            if zeile.lstrip().startswith("'"):
                continue
            groesse += len(zeile.rstrip("\r\n").strip())


def main():
    fehler, warnungen, n = [], [], 0
    for pfad in sorted(glob.glob(os.path.join(ROOT, "src", "**", "*.*"), recursive=True)):
        if os.path.splitext(pfad)[1].lower() not in (".bas", ".cls", ".frm", ".doccls"):
            continue
        for name, groesse in prozeduren(pfad):
            n += 1
            rel = os.path.relpath(pfad, ROOT)
            if groesse >= GRENZE:
                fehler.append(f"{rel} {name}: {groesse} Zeichen (Grenze {GRENZE}), Prozedur aufteilen")
            elif groesse >= WARNUNG:
                warnungen.append(f"{rel} {name}: {groesse} Zeichen (Warnung ab {WARNUNG})")
    for w in warnungen:
        print("WARNUNG", w)
    if fehler:
        for f in fehler:
            print("FEHLER ", f)
        sys.exit(1)
    print(f"OK      {n} Prozeduren geprüft, größte unter {GRENZE} Zeichen")


if __name__ == "__main__":
    main()
