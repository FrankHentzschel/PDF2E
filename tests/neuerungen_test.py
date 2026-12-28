"""Prüft die Anwendertexte für das Fenster „Neuerungen nach einem Update“.

Jede Version in modProdukt.Versionen ab der ältesten Zeile von
modProdukt.Neuerungen braucht dort einen Eintrag (leerer Text = nur intern).
Außerdem: keine Einträge für unbekannte Versionen, keine doppelten, kurze Texte
ohne Begriffe aus der Programmierung, die aktuelle Version hat einen Text.
Datum in Versionen: tt.mm.jjjj, optional mit hh:mm; ab der aktuellen Version Pflicht
(Fenster und Blatt Versionshistorie zeigen die Uhrzeit).

Aufruf:  python tests/neuerungen_test.py
"""
import os
import re
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PRODUKTE = ("pdf2e", "xl2e", "txt2e")
MAX_LAENGE = 300
# Begriffe, die in Anwendertexten nichts zu suchen haben
VERBOTEN = re.compile(r"\b(BT-\d+|BG-\d+|BR-[A-Z]+|mod[A-Z]\w+|Schema \d|Backend|VBA|Regex|CreateProcess|cmd\.exe|ListView|Registry)\b")


def vt(v):
    return tuple(int(x) for x in v.split("."))


def funktion(s, name):
    m = re.search(r"Public Function " + name + r"\(\) As Collection(.*?)End Function", s, re.S)
    if not m:
        return None
    return re.sub(r'" & _\r?\n\s*"', "", m.group(1))


def pruefen(prod):
    fehler = []
    s = open(os.path.join(ROOT, "src", prod, "modProdukt.bas"), encoding="cp1252").read()
    version = re.search(r'TOOL_VERSION As String = "([\d.]+)"', s).group(1)
    v_teil = funktion(s, "Versionen")
    # ältere Einträge in eigener Prozedur (64-KB-Grenze, ab PDF2E 1.64.11)
    for m in re.finditer(r"Private Sub Versionen\w+\(ByVal c As Collection\)(.*?)End Sub", s, re.S):
        if v_teil is not None:
            v_teil += re.sub(r'" & _\r?\n\s*"', "", m.group(1))
    n_teil = funktion(s, "Neuerungen")
    if n_teil is None:
        return [f"{prod}: Funktion Neuerungen fehlt in modProdukt"]
    versionen = re.findall(r'c\.Add Array\("([\d.]+)", "', v_teil)
    for v, d in re.findall(r'c\.Add Array\("([\d.]+)", "([^"]*)", "', v_teil):
        if not re.fullmatch(r"\d\d\.\d\d\.\d{4}( \d\d:\d\d)?", d):
            fehler.append(f"{prod} {v}: Datum '{d}' nicht im Format tt.mm.jjjj oder tt.mm.jjjj hh:mm")
        elif v == version and " " not in d:
            fehler.append(f"{prod} {v}: aktuelle Version braucht Datum mit Uhrzeit (tt.mm.jjjj hh:mm)")
    eintraege = re.findall(r'c\.Add Array\("([\d.]+)", "((?:[^"]|"")*)"\)', n_teil)
    if not eintraege:
        return [f"{prod}: Neuerungen ist leer"]
    texte = {}
    for v, t in eintraege:
        if v in texte:
            fehler.append(f"{prod} {v}: doppelt in Neuerungen")
        texte[v] = t.replace('""', '"')
    aelteste = min(texte, key=vt)
    for v in versionen:
        if vt(v) >= vt(aelteste) and v not in texte:
            fehler.append(f"{prod} {v}: steht in Versionen, aber nicht in Neuerungen (Anwendertext oder \"\" eintragen)")
    for v, t in texte.items():
        if v not in versionen:
            fehler.append(f"{prod} {v}: in Neuerungen, aber nicht in Versionen")
        if len(t) > MAX_LAENGE:
            fehler.append(f"{prod} {v}: Anwendertext zu lang ({len(t)} > {MAX_LAENGE} Zeichen)")
        m = VERBOTEN.search(t)
        if m:
            fehler.append(f"{prod} {v}: Fachbegriff '{m.group(0)}' im Anwendertext")
    if not texte.get(version, "").strip():
        fehler.append(f"{prod} {version}: aktuelle Version braucht einen Anwendertext")
    return fehler


def main():
    alle = []
    for p in PRODUKTE:
        f = pruefen(p)
        alle += f
        if not f:
            print(f"OK      {p.upper()}: Neuerungen vollständig")
    for f in alle:
        print("FEHLER  " + f)
    sys.exit(1 if alle else 0)


if __name__ == "__main__":
    main()
