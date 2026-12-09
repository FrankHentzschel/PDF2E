"""Prüft, ob die Anwenderhilfe (doku/anwenderhilfe.md) zum Code passt.

Für PDF2E, XL2E und TXT2E muss im gefilterten Hilfetext vorkommen:
- jedes Stammdatenblatt (modDaten.Tabellen),
- jede Spalte der Blätter Empfaenger, Bankkonten, Zahlungskonditionen (vorlage/build_xlsx.py),
  Lieferorte und Pfandartikel (modEinlesen),
- jede Zeile des Blatts Brauerei (vorlage/build_xlsx.py, je Produkt),
- jedes Feld und jeder Platzhalter der Mailvorlage (modMail),
- jeder Wert der Spalte "Vorgaben", den der Code auswertet (modEinlesen, modPruefen, modMail),
- jede Einstellung aus vorlage/build_xlsx.py, außer den technischen in TECHNISCH.

Kommt eine neue Spalte, Vorgabe oder Einstellung dazu, schlägt der Test fehl, bis die
Hilfe ergänzt ist (oder die Einstellung bewusst in TECHNISCH eingetragen wird).
vorlage/pakete.py führt den Test vor dem Paketbau aus.

Aufruf:  python tests/anwenderhilfe_test.py
"""
import importlib.util
import os
import re
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))

# Einstellungen, die nur der Betreuer bei der Einrichtung setzt und die nicht in die
# Anwenderhilfe gehören (stehen in ANLEITUNG.md bzw. ANLEITUNG_XL2E.md)
TECHNISCH = {
    "pdftotext-Pfad", "Eingangsordner", "Ausgabeordner", "Dateinamenszusatz", "Layout", "Layout-Variante",
    "Einheit Ware", "Einheit Pfand", "Pfandart", "Profil", "Prüfbericht anzeigen", "Quellcode-Ordner",
    "Textdatei behalten", "Anwendungslogo", "Firmenlogo", "Firmenlogo-Position", "Backup-Ordner",
    "Backup behalten", "Quellblatt", "Briefkopf", "Briefkopf-Logo", "Briefpapier-Vorlage", "Briefpapier-Ränder (mm)", "Briefpapier-Anschrift ab (mm)",
    "Briefpapier Seite 1 (PDF)", "Briefpapier Folgeseiten (PDF)", "qpdf-Pfad",
    "E-Rechnung-Adapter", "Einrichtung beim Start prüfen", "Musterrechnungen-Ordner",
}


def lesen(pfad):
    roh = open(os.path.join(ROOT, pfad), "rb").read()
    try:
        return roh.decode("utf-8")
    except UnicodeDecodeError:
        return roh.decode("cp1252")


def hilfetext(prod):
    spec = importlib.util.spec_from_file_location("hilfe", os.path.join(ROOT, "doku", "anwenderhilfe_pdf.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.quelltext(prod)


def build_listen(prod):
    """Spaltenköpfe, Brauerei-Zeilen und Einstellungen aus vorlage/build_xlsx.py (je Produkt)."""
    s = lesen("vorlage/build_xlsx.py")
    koepfe = {}
    for blatt in ("Bankkonten", "Zahlungskonditionen", "Empfaenger"):
        m = re.search(r'create_sheet\("%s"\)\s*\n(?:.*\n)*?header\(ws,\[([^\]]*)\]' % blatt, s)
        koepfe[blatt] = re.findall(r'"([^"]+)"', m.group(1))
    m = re.search(r'ws=wb.create_sheet\("Brauerei"\)(.*?)\nfor i,\(a,b,c\)', s, re.S)
    teil_xl, teil_pdf = m.group(1).split(" if BRIEF else ")
    brauerei = re.findall(r'\("([^"]+)","', teil_xl if prod in ("xl2e", "txt2e") else teil_pdf)
    m = re.search(r"EINST=\[(.*?)\]\n", s, re.S)
    einst = re.findall(r'^\("([^"]+)"', m.group(1), re.M)
    if prod in ("xl2e", "txt2e"):
        einst = [e for e in einst if e not in ("pdftotext-Pfad", "Layout", "Layout-Variante", "Textdatei behalten")]
        if prod == "xl2e":
            einst += re.findall(r'EINST\+=\[\("([^"]+)"', s)
        m = re.search(r"    EINST\+=\[\n(.*?)\]\n", s, re.S)
        einst += re.findall(r'^\s*\("([^"]+)"', m.group(1), re.M)
    return koepfe, brauerei, einst


def code_listen(prod):
    ordner = f"src/{prod}/"
    daten = lesen(ordner + "modDaten.bas")
    einl = lesen(ordner + "modEinlesen.bas")
    pruef = lesen(ordner + "modPruefen.bas")
    mail = lesen(ordner + "modMail.bas")
    m = re.search(r"Tabellen = Array\((.*?)\)", daten, re.S)
    blaetter = re.findall(r'"([^"]+)"', m.group(1))
    blaetter += [re.search(r'BLATT_LIEFERORTE As String = "([^"]+)"', einl)[1]]
    lieferorte = re.findall(r'"([^"]+)"', re.search(r'Array\("Lieferort", "Name", "GLN", "Bemerkung"\)', einl)[0])
    pfand = re.findall(r'"([^"]+)"', re.search(r'Array\("Leergut-Nr\.",[^)]*\)', einl)[0])
    m = re.search(r"zeilen = Array\((.*?)\)\)\s*$", mail, re.S | re.M)
    mailfelder = [f for f in re.findall(r'Array\("([^"]*)"', m.group(1)) if f and f not in ("Feld", "Platzhalter")]
    platzhalter = sorted(set(re.findall(r"\{[A-Za-z]+\}", m.group(1))))
    vorgaben = set()
    for text in (einl, pruef, mail):
        vorgaben |= set(re.findall(r'EmpfaengerVorgabe\(\)\s*[<>=]+\s*"([A-Z0-9]+)"', text))
        for case in re.findall(r'Select Case EmpfaengerVorgabe\(\)(.*?)End Select', text, re.S):
            vorgaben |= set(re.findall(r'"([A-Z0-9]+)"', case))
    for m in re.finditer(r'SP_E_VORGABEN\)\.Value = "([A-Z0-9]+)"', einl):
        vorgaben.add(m.group(1))
    return blaetter, lieferorte, pfand, mailfelder, platzhalter, sorted(vorgaben)


def abschnitt(text, titel):
    """Text des Abschnitts '### <titel>...' bis zur nächsten Überschrift."""
    m = re.search(r"^###\s+" + re.escape(titel) + r".*?$(.*?)(?=^#{1,3}\s|\Z)", text, re.S | re.M)
    return m.group(1) if m else ""


def erste_zellen(teil):
    return [z.strip().strip("|").split("|")[0].strip() for z in teil.splitlines() if z.startswith("|")]


def pruefen(prod):
    text = hilfetext(prod)
    fehlt = []

    def muss(wert, wo):
        if wert not in text:
            fehlt.append(f"{wo}: '{wert}'")

    def zeile(wert, blatt, wo):
        """Wert muss im Abschnitt des Blatts als erste Tabellenspalte stehen."""
        zellen = erste_zellen(abschnitt(text, blatt))
        if not any(wert == z or wert in [t.strip() for t in z.split(",")] for z in zellen):
            fehlt.append(f"{wo} (eigene Tabellenzeile im Abschnitt '### {blatt}'): '{wert}'")

    koepfe, brauerei, einst = build_listen(prod)
    blaetter, lieferorte, pfand, mailfelder, platzhalter, vorgaben = code_listen(prod)
    for b in blaetter:
        muss(b, "Blatt")
    for blatt, spalten in koepfe.items():
        for sp in spalten:
            if blatt == "Empfaenger":
                zeile(sp, blatt, "Spalte im Blatt Empfaenger")
            else:
                muss(sp, f"Spalte im Blatt {blatt}")
    for sp in lieferorte:
        zeile(sp, "Lieferorte", "Spalte im Blatt Lieferorte")
    for sp in pfand:
        zeile(sp, "Pfandartikel", "Spalte im Blatt Pfandartikel")
    for z in brauerei:
        zeile(z, "Brauerei", "Zeile im Blatt Brauerei")
    for f in mailfelder:
        zeile(f, "Mailvorlage", "Feld im Blatt Mailvorlage")
    for p in platzhalter:
        muss(p, "Platzhalter der Mailvorlage")
    for v in vorgaben:
        muss(f"`{v}`", "Wert der Spalte Vorgaben")
    for e in einst:
        if e not in TECHNISCH:
            muss(e, "Einstellung (oder in TECHNISCH eintragen)")
            zeile(e, "Einstellungen", "Einstellung (oder in TECHNISCH eintragen)")
    return fehlt, len(vorgaben)


def main():
    gesamt = 0
    for prod in ("pdf2e", "xl2e", "txt2e"):
        fehlt, n = pruefen(prod)
        if fehlt:
            gesamt += len(fehlt)
            print(f"{prod.upper()}: in doku/anwenderhilfe.md fehlt")
            for f in fehlt:
                print("  - " + f)
        else:
            print(f"{prod.upper()}: OK ({n} Vorgaben-Werte geprüft)")
    sys.exit(1 if gesamt else 0)


if __name__ == "__main__":
    main()
