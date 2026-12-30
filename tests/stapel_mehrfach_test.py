"""Mehrfachauswahl im Stapelfenster (ab PDF2E 1.65.0 / XL2E 1.57.0 / TXT2E 1.37.0).

Frank 30.12.2026: Strg/Umschalt+Klick markiert mehrere Rechnungen; "Prüfen" und
"E-Rechnung erzeugen" gelten dann für die markierten. Beim Erzeugen eine Rückfrage
vorab (bei Warnungen Ja/Nein), danach keine Meldung je Rechnung, am Ende eine Übersicht.

Der Test liest den VBA-Quelltext und prüft je Produkt:
1. Die ListView erlaubt Mehrfachauswahl, die Knöpfe verzweigen ab zwei markierten.
2. Alle aus frmStapel aufgerufenen neuen Prozeduren gibt es öffentlich in modStapel.
3. In ZugferdErzeugenAblauf (modZugferd) steht jede MsgBox entweder in Melden oder
   in einem Zweig, der im Serienlauf (mSerie) nicht erreicht wird; keine MsgBox ist
   im Serienlauf möglich.
4. Laden einer Rechnung und Leeren des Stapels beenden die Mehrfachauswahl.

Aufruf:  python tests/stapel_mehrfach_test.py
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


def oeffentlich(text, name):
    return re.search(r"^Public (?:Sub|Function) " + name + r"\b", text, re.M) is not None


def pruefen(prod):
    frm = lesen(prod, "frmStapel.frm")
    stp = lesen(prod, "modStapel.bas")
    zug = lesen(prod, "modZugferd.bas")

    # 1. Mehrfachauswahl und Verzweigung der Knöpfe
    assert "mLv.MultiSelect = True" in frm, "ListView ohne MultiSelect"
    for knopf, ziel in (("btnPruefenEine_Click", "StapelMarkiertePruefen"), ("btnErzeugen_Click", "StapelMarkierteErzeugen")):
        p = prozedur(frm, knopf)
        assert "MarkierungUebernehmen() >= 2" in p and ziel in p, f"{knopf} verzweigt nicht auf {ziel}"

    # 2. aufgerufene Prozeduren öffentlich vorhanden
    for name in ("StapelMarkiertePruefen", "StapelMarkierteErzeugen", "StapelMarkierungSetzen", "StapelMarkiertAnzahl",
                 "StapelIstMarkiert", "StapelLaufText"):
        assert oeffentlich(stp, name), f"modStapel.{name} fehlt oder ist nicht Public"
        assert name in frm, f"frmStapel ruft {name} nicht auf"
    for name in ("MarkierteListe", "AuswahlGeaendert"):
        assert oeffentlich(frm, name), f"frmStapel.{name} fehlt oder ist nicht Public"
    assert oeffentlich(zug, "ZugferdErzeugenSerie"), "modZugferd.ZugferdErzeugenSerie fehlt"
    assert "ZugferdErzeugenSerie" in prozedur(stp, "MarkierteErzeugenAblauf")

    # 3. keine MsgBox im Serienlauf
    abl = prozedur(zug, "ZugferdErzeugenAblauf").split("\n")
    for i, zeile in enumerate(abl):
        if "MsgBox" not in zeile or zeile.strip().startswith("'"):
            continue
        davor = "\n".join(abl[max(0, i - 8):i])
        geschuetzt = re.search(r"If mSerie Then[\s\S]*?(Exit Sub|ElseIf)", davor) or "And Not mSerie Then" in zeile + "\n".join(abl[max(0, i - 1):i])
        assert geschuetzt, f"MsgBox ohne Serien-Schutz in ZugferdErzeugenAblauf: {zeile.strip()}"
    assert "If mSerie Then" in prozedur(zug, "Melden")

    # 4. Markierung endet beim Laden und Leeren
    for name in ("ZeileLaden", "StapelLeeren", "StapelLeerenKnopf"):
        assert 'mMarkiert = ""' in prozedur(stp, name), f"{name} beendet die Mehrfachauswahl nicht"
    # 5. Ausgangspunkt für Umschalt+Klick nach jedem Neuaufbau der Liste (ab 1.65.1)
    lf = prozedur(frm, "ListeFuellen")
    assert lf.index("ListViewMarke(mLv)") < lf.index("ListItems.Clear"), "Ausgangspunkt nicht vor dem Leeren gemerkt"
    assert "ListViewMarkeSetzen mLv" in lf, "Ausgangspunkt nach dem Neuaufbau nicht gesetzt"
    fen = lesen(prod, "modFenster.bas")
    assert oeffentlich(fen, "ListViewMarke") and oeffentlich(fen, "ListViewMarkeSetzen")
    assert "ByVal lParam As LongPtr" in fen, "SendMessage für Zahl-lParam fehlt (64 Bit)"
    # Rückfrage bei Warnungen (Frank: nachfragen statt auslassen)
    erz = prozedur(stp, "MarkierteErzeugenAblauf")
    assert "vbYesNoCancel" in erz and "mitWarnung" in erz, "keine Rückfrage für Rechnungen mit Warnung"
    # 6. schon erzeugte: Rückfrage "erneut erzeugen", dann ersetzen ohne Überspringen (ab 1.65.3)
    assert "erneut.Add z" in erz and "ZugferdErzeugenSerie(grund, ersetzen)" in erz, "keine Rückfrage für schon erzeugte"
    assert "And Not mSerieErsetzen Then" in prozedur(zug, "ZugferdErzeugenAblauf"), "erneut erzeugen würde übersprungen"


def main():
    fehler = 0
    for prod in PRODUKTE:
        try:
            pruefen(prod)
            print(f"OK      {prod.upper()}: Mehrfachauswahl im Stapelfenster")
        except AssertionError as e:
            fehler += 1
            print(f"FEHLER  {prod.upper()}: {e}")
    sys.exit(1 if fehler else 0)


if __name__ == "__main__":
    main()
