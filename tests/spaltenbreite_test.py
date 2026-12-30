"""Spaltenbreiten in den Stammdatenblättern (ab PDF2E 1.64.18 / XL2E 1.56.17 / TXT2E 1.36.18).

Hintergrund (Frank 28.12.2026): BlattLaden (modDaten) läuft bei jedem Wechsel in ein
Stammdatenblatt. Bis 1.64.17 setzte es bei jeder Spalte, deren Überschrift gleich dem
Feldnamen ist (Bemerkung, Vorgaben, Wert, Hinweis, IBAN, ...), die Breite auf 16 zurück.

Der Test prüft je Produkt:
1. Für jede Spalte jedes Stammdatenblatts im eingeschwungenen Zustand (Überschrift = Titel
   aus SpaltenTitel) liefert UeberschriftNachziehen False, also kein Eingriff beim Blattwechsel.
   Die Bedingung wird aus dem VBA-Quelltext gelesen und nachgerechnet.
2. Eine leere Überschrift und ein interner Feldname mit abweichendem Titel werden nachgezogen.
3. In BlattLaden steht jede Zuweisung an ColumnWidth unter der Bedingung "Überschrift leer".
4. modSpalten ist eingebunden: Merken beim Blattwechsel und Schließen, Wiederherstellen beim
   Start und nach dem Neuaufbau der Blätter Einrichtung und Selbsttest.

Aufruf:  python tests/spaltenbreite_test.py
"""
import os
import re
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PRODUKTE = ["pdf2e", "xl2e", "txt2e"]


def lesen(prod, modul):
    return open(os.path.join(ROOT, "src", prod, modul), encoding="cp1252").read().replace("\r\n", "\n")


def prozedur(text, name):
    m = re.search(r"^(?:Public |Private )?(?:Sub|Function) " + name + r"\b.*?^End (?:Sub|Function)", text, re.M | re.S)
    if not m:
        raise AssertionError(f"Prozedur {name} fehlt")
    return m.group(0)


def konstanten(text):
    return dict(re.findall(r'^(?:Public|Private) Const (\w+) As String = "([^"]*)"', text, re.M))


def felder(text, konst):
    body = prozedur(text, "Felder")
    erg = {}
    for blatt, liste in re.findall(r'Case ("[^"]+"|\w+):\s+Felder = Array\(((?:[^()]|_\n)*)\)', body):
        blatt = blatt.strip('"') if blatt.startswith('"') else konst.get(blatt, blatt)
        erg[blatt] = [f.split(":")[0] for f in re.findall(r'"([^"]+)"', liste)]
    return erg


def titel_funktion(text, konst):
    body = prozedur(text, "SpaltenTitel")
    karte = {}
    for m in re.finditer(r'Case (?:"(\w+)\|(\w+)"|(\w+) & "\|(\w+)"):\s+SpaltenTitel = "([^"]+)"', body):
        blatt = m.group(1) or konst.get(m.group(3), m.group(3))
        feld = m.group(2) or m.group(4)
        karte[(blatt, feld)] = m.group(5)
    return lambda blatt, feld: karte.get((blatt, feld), feld)


def nachziehen_funktion(text):
    """UeberschriftNachziehen aus dem VBA-Quelltext in Python übersetzen."""
    body = prozedur(text, "UeberschriftNachziehen")
    m1 = re.search(r"If Len\(alt\) = 0 Then UeberschriftNachziehen = True: Exit Function", body)
    m2 = re.search(r"UeberschriftNachziehen = \((.+)\)\s*$", body, re.M)
    if not (m1 and m2):
        raise AssertionError("UeberschriftNachziehen hat nicht die erwartete Form")
    ausdruck = m2.group(1).replace("<>", "!=").replace(" = ", " == ").replace(" And ", " and ").replace(" Or ", " or ")

    def f(alt, feld, titel):
        if len(alt) == 0:
            return True
        return eval(ausdruck, {}, {"alt": alt, "feld": feld, "titel": titel})
    return f


def pruefe(prod):
    daten = lesen(prod, "modDaten.bas")
    konst = konstanten(daten)
    for modul in ("modEinlesen.bas", "modProdukt.bas", "modHilfen.bas"):
        try:
            konst.update(konstanten(lesen(prod, modul)))
        except FileNotFoundError:
            pass
    tab = felder(daten, konst)
    titel = titel_funktion(daten, konst)
    nach = nachziehen_funktion(daten)
    if len(tab) < 6:
        raise AssertionError(f"nur {len(tab)} Blätter in Felder erkannt")
    gleich = []
    for blatt, fl in tab.items():
        for feld in fl:
            t = titel(blatt, feld)
            if nach(t, feld, t):
                raise AssertionError(f"{blatt}/{feld}: Überschrift '{t}' würde bei jedem Blattwechsel neu gesetzt")
            if t == feld:
                gleich.append(f"{blatt}/{feld}")
            if not nach("", feld, t):
                raise AssertionError(f"{blatt}/{feld}: leere Überschrift wird nicht ergänzt")
            if t != feld and not nach(feld, feld, t):
                raise AssertionError(f"{blatt}/{feld}: interner Feldname wird nicht durch '{t}' ersetzt")
    if "Empfaenger/Bemerkung" not in gleich:
        raise AssertionError("Testannahme falsch: Empfaenger/Bemerkung sollte Titel = Feldname haben")

    laden = prozedur(daten, "BlattLaden")
    zeilen = laden.split("\n")
    for i, z in enumerate(zeilen):
        if "ColumnWidth" in z and "=" in z.split("ColumnWidth", 1)[1]:
            if not re.search(r"If Len\(CStr\(ws\.Cells\(1, s\)\.Value\)\) = 0 Then ws\.Columns\(s\)\.ColumnWidth", z):
                raise AssertionError(f"BlattLaden setzt eine Breite ohne Bedingung 'Überschrift leer': {z.strip()}")
    if "UeberschriftNachziehen(" not in laden:
        raise AssertionError("BlattLaden nutzt UeberschriftNachziehen nicht")

    pruef = [
        ("modDaten.bas", "DatenBlattAktiviert", "SpaltenBlattWechsel sh"),
        ("modAnwendung.bas", "SpeicherfrageVermeiden", "SpaltenbreitenMerken"),
        ("modAnwendung.bas", "ProduktNachStart", "SpaltenbreitenWiederherstellen"),
        ("modAnwendung.bas", "AnwendungStart", "SpaltenStartBeginn"),
        ("modEinrichtung.bas", "BlattAbschliessen", "SpaltenBlattWiederherstellen mWs"),
        ("modSelbsttest.bas", "SelbsttestBlatt", "SpaltenBlattWiederherstellen ws"),
    ]
    for modul, proz, aufruf in pruef:
        if aufruf not in prozedur(lesen(prod, modul), proz):
            raise AssertionError(f"{modul}.{proz}: Aufruf '{aufruf}' fehlt")
    start = prozedur(lesen(prod, "modAnwendung.bas"), "ProduktNachStart")
    if start.index("SpaltenbreitenWiederherstellen") < start.index('"Start: EinrichtungBeimStart fertig"'):
        raise AssertionError("ProduktNachStart: Wiederherstellen muss nach der Einrichtungsprüfung kommen")
    return len(gleich)


def main():
    fehler = 0
    for prod in PRODUKTE:
        try:
            n = pruefe(prod)
            print(f"OK      {prod.upper()}: kein Zurücksetzen der Breiten beim Blattwechsel ({n} Spalten mit Titel = Feldname geprüft)")
        except AssertionError as e:
            fehler += 1
            print(f"FEHLER  {prod.upper()}: {e}")
    sys.exit(1 if fehler else 0)


if __name__ == "__main__":
    main()
