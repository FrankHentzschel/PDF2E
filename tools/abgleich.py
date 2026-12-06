"""Gemeinsame VBA-Module zwischen den Produktordnern abgleichen.

Jedes Produkt (PDF2E, XL2E, ...) hat unter src/<produkt>/ alle Module seiner
Arbeitsmappe, so wie VbaSync sie exportiert. Die in src/gemeinsam.txt
genannten Dateien müssen in den Produktordnern identisch sein. Steht hinter
dem Dateinamen eine Liste von Produkten (z. B. "modParserBSI.bas pdf2e txt2e"),
gilt die Zeile nur für diese; ohne Liste für alle (Modulgruppen ab TXT2E 1.0.0,
damit jede Mappe nur die Module bekommt, die sie braucht).

  python tools/abgleich.py               prüft; Rückgabe 1, wenn Kopien abweichen
  python tools/abgleich.py --von pdf2e   kopiert die gemeinsamen Dateien aus
                                         src/pdf2e in die anderen Produktordner
                                         ihrer Gruppe
Produktordner = Unterordner von src/ mit einer modProdukt.bas.
"""
import os
import shutil
import sys

SRC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "src")


def gemeinsame_dateien():
    """Liste (datei, produkte); produkte = None heißt alle Produktordner."""
    erg = []
    with open(os.path.join(SRC, "gemeinsam.txt"), encoding="utf-8") as f:
        for z in f:
            if not z.strip() or z.lstrip().startswith("#"):
                continue
            teile = z.split()
            erg.append((teile[0], teile[1:] or None))
    return erg


def fuer(produkte_zeile):
    """Produktordner, für die eine Zeile aus gemeinsam.txt gilt."""
    alle = produkte()
    if produkte_zeile is None:
        return alle
    fehlt = [p for p in produkte_zeile if p not in alle]
    if fehlt:
        sys.exit(f"gemeinsam.txt nennt unbekannte Produktordner: {', '.join(fehlt)}")
    return [p for p in alle if p in produkte_zeile]


def produkte():
    return sorted(d for d in os.listdir(SRC) if os.path.isfile(os.path.join(SRC, d, "modProdukt.bas")))


def inhalt(pfad):
    """Dateiinhalt ohne Unterschied CRLF/LF, damit Checkout-Einstellungen keine Rolle spielen."""
    if not os.path.exists(pfad):
        return None
    return open(pfad, "rb").read().replace(b"\r\n", b"\n")


def pruefen():
    fehler = []
    for datei, gruppe in gemeinsame_dateien():
        prods = fuer(gruppe)
        staende = {p: inhalt(os.path.join(SRC, p, datei)) for p in prods}
        if None in staende.values():
            fehlt = [p for p, s in staende.items() if s is None]
            fehler.append(f"{datei}: fehlt in {', '.join(fehlt)}")
        elif len(set(staende.values())) > 1:
            fehler.append(f"{datei}: unterschiedlich in {', '.join(prods)}")
    for f in fehler:
        print("ABWEICHUNG  " + f)
    print(("OK" if not fehler else "FEHLER") + f"  {len(gemeinsame_dateien())} gemeinsame Dateien in {', '.join(produkte())}")
    return not fehler


def kopieren(von):
    prods = produkte()
    if von not in prods:
        sys.exit(f"Unbekannter Produktordner '{von}'. Vorhanden: {', '.join(prods)}")
    for datei, gruppe in gemeinsame_dateien():
        ziele = fuer(gruppe)
        if von not in ziele:
            continue
        quelle = os.path.join(SRC, von, datei)
        for p in ziele:
            ziel = os.path.join(SRC, p, datei)
            if p != von and inhalt(quelle) != inhalt(ziel):
                shutil.copyfile(quelle, ziel)
                print(f"kopiert  {von}/{datei} -> {p}/")


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--von":
        kopieren(sys.argv[2])
    sys.exit(0 if pruefen() else 1)
