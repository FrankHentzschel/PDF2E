"""Sammeldatei (XL2E, modSammel): mehrere Rechnungen in einer BSI-Excel-Datei
erkennen und aufteilen. Python-Nachbau von modSammel.Abschnitte/KopieVermerk.

Ohne Argument: erfundene Sammeldatei (im Test erzeugt) mit Folgeseite
(ÜBERTRAG), Gutschrift ohne Nummer, exakter Kopie und Duplikat-Vermerk.
Echte Datei (Kundendaten, nicht im Repository): Umgebungsvariable XL2E_SAMMEL
oder Pfad als Argument; jede Teilrechnung läuft dann durch tests/xl_parser_test.py.

Aufruf:  python tests/xl_sammel_test.py [Sammeldatei.xlsx]
"""
import os
import re
import sys
import tempfile

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
LEER_VOR_ANSCHRIFT = 3


def txt(ws, z, sp):
    v = ws.cell(z, sp).value
    return "" if v is None else str(v).strip()


def zeile_leer(ws, z, spalten):
    return all(txt(ws, z, sp) == "" for sp in range(1, spalten + 1))


def kopf_nummer(s):
    m = re.match(r"^\s*\d+\s+(\d{5,})", s)
    return m.group(1) if m else ""


def abschnitte(ws):
    """Liste (von, bis, nr) wie modSammel.Abschnitte."""
    letzte, spalten = ws.max_row, max(ws.max_column, 12)
    kopf, summe, nr = [], [], []
    akt, ende = "", False
    for z in range(1, letzte + 1):
        if "Kun-Nr" in txt(ws, z, 9):
            wert = kopf_nummer(txt(ws, z + 1, 9))
            if not kopf or ende or (wert and akt and wert != akt):
                kopf.append(z); summe.append(0); nr.append(wert)
                akt, ende = wert, False
            elif not akt and wert:
                akt = wert; nr[-1] = wert
        elif kopf:
            g = txt(ws, z, 7).replace(" ", "").replace("-", "").upper()
            if g in ("RECHNUNGSBETRAG", "MINUSRECHNUNGSBETRAG", "GUTSCHRIFT"):
                ende = True; summe[-1] = z
    n = len(kopf)
    if n == 0:
        return []
    von, bis = [1] + [0] * (n - 1), [0] * n
    for k in range(1, n):
        vor_ende = summe[k - 1] or kopf[k - 1] + 1
        r = kopf[k] - 1
        while r > vor_ende and zeile_leer(ws, r, spalten): r -= 1
        while r > vor_ende and not zeile_leer(ws, r, spalten): r -= 1
        adr, lc = r + 1, r
        while lc > vor_ende and zeile_leer(ws, lc, spalten): lc -= 1
        von[k] = adr - LEER_VOR_ANSCHRIFT
        if von[k] <= lc: von[k] = lc + 1
        bis[k - 1] = von[k] - 1
    bis[n - 1] = letzte
    return list(zip(von, bis, nr))


def kopie_vermerk(ws, von, bis):
    for z in range(von, bis + 1):
        if txt(ws, z, 2) == "Art-Nr":
            return False
        for sp in range(1, 15):
            if txt(ws, z, sp).replace(" ", "").upper() in ("DUPLIKAT", "KOPIE", "RECHNUNGSKOPIE"):
                return True
    return False


def signatur(ws, von, bis):
    return "\x01".join(txt(ws, z, sp) for z in range(von, bis + 1) for sp in range(1, 15))


def aufteilen(ws):
    """Liste (von, bis, nr, kopie) wie modSammel.SammelTeile."""
    teile, erg = abschnitte(ws), []
    for k, (v, b, nr) in enumerate(teile):
        kopie = kopie_vermerk(ws, v, b)
        if not kopie and nr:
            kopie = any(nr == n2 and signatur(ws, v, b) == signatur(ws, v2, b2) for v2, b2, n2 in teile[:k])
        erg.append((v, b, nr, kopie))
    return erg


def teil_schreiben(ws, von, bis, ziel):
    wb = openpyxl.Workbook(); t = wb.active; t.title = ws.title
    for z in range(von, bis + 1):
        for sp in range(1, ws.max_column + 1):
            v = ws.cell(z, sp).value
            if v is not None:
                t.cell(z - von + 1, sp).value = v
    wb.save(ziel)


# ---------------------------------------------------------------- erfundenes Muster
def rechnung(zeilen, kunde, nr, anschrift, ware, summe="RECHNUNGSBETRAG", vermerk=None, folgeseite=False):
    """Hängt eine Rechnung im BSI-Layout an (Liste von {spalte: wert} je Zeile)."""
    z = [{}, {1: " "}, {1: " "}]
    for i, a in enumerate(anschrift):
        z.append({4: a, 9: "R E C H N U N G"} if i == len(anschrift) - 1 else {4: a})
    z.append({9: vermerk or "   "})
    z += [{1: " "}, {1: " "}]
    z.append({9: "Kun-Nr.    RechNr", 11: "Datum"})
    z.append({9: f" {kunde}       {nr}", 11: "16.12.2026"})
    z.append({2: "Art-Nr", 4: "Bezeichnung", 8: "Ka/Fa", 12: "Betrag "})
    z.append({2: " 4", 4: ware, 8: "  1 ", 11: " 11,05 ", 12: " 11,05 "})
    if folgeseite:   # Seitenende, Folgeseite mit Kopf derselben Rechnung
        z.append({4: "ÜBERTRAG", 12: " 11,05 "})
        z += [{1: " "}, {4: anschrift[0]}, {9: "Kun-Nr.    RechNr"}, {9: f" {kunde}       {nr}"},
              {2: "Art-Nr"}, {4: "ÜBERTRAG", 12: " 11,05 "}, {2: " 5", 4: "Bock", 12: " 12,50 "}]
    z.append({7: summe.replace("GUTSCHRIFT", "G U T - S C H R I F T"), 12: " 13,15 ", 13: "€"})
    z.append({4: "Zahlbar sofort ohne Abzug"})
    zeilen += z


def muster(pfad):
    zeilen = []
    rechnung(zeilen, "10503", "2602701", ["Gasthof A", "Hauptstr. 1", "08280 Ort"], "Pils")
    rechnung(zeilen, "10505", "2602702", ["Pension B", "Fam. B", "Weg 2", "08280 Ort"], "Export", folgeseite=True)
    rechnung(zeilen, "10815", "", ["Verein C", "09465 Ort"], "Gutschrift Leergut", summe="GUTSCHRIFT")
    rechnung(zeilen, "10503", "2602701", ["Gasthof A", "Hauptstr. 1", "08280 Ort"], "Pils")        # exakte Kopie
    rechnung(zeilen, "11005", "2602704", ["Kunde D", "09385 Ort"], "Pils", vermerk="D U P L I K A T")
    rechnung(zeilen, "11005", "2602705", ["Kunde E", "09385 Ort"], "Pils")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "PA400_00"
    for i, z in enumerate(zeilen, 1):
        for sp, v in z.items():
            ws.cell(i, sp).value = v
    wb.save(pfad)


def selbsttest():
    pfad = os.path.join(tempfile.mkdtemp(), "sammel.xlsx")
    muster(pfad)
    ws = openpyxl.load_workbook(pfad).worksheets[0]
    erg = aufteilen(ws)
    nummern = [(nr, kopie) for _, _, nr, kopie in erg]
    soll = [("2602701", False), ("2602702", False), ("", False), ("2602701", True), ("2602704", True), ("2602705", False)]
    fehler = []
    if nummern != soll:
        fehler.append(f"Rechnungen {nummern}, erwartet {soll}")
    # jede Teilrechnung beginnt mit drei Leerzeilen, dann Anschrift
    for v, b, nr, _ in erg:
        erste = next(z for z in range(v, b + 1) if txt(ws, z, 4))
        if erste - v != LEER_VOR_ANSCHRIFT:
            fehler.append(f"{nr or 'ohne Nr.'}: Anschrift in Zeile {erste - v + 1} statt {LEER_VOR_ANSCHRIFT + 1}")
    # lückenlos: jede Zeile genau einer Rechnung
    if [e[0] for e in erg][1:] != [e[1] + 1 for e in erg][:-1] or erg[-1][1] != ws.max_row:
        fehler.append("Rechnungen nicht lückenlos")
    # Folgeseite gehört zur Rechnung 2602702
    if "ÜBERTRAG" not in [txt(ws, z, 4) for z in range(erg[1][0], erg[1][1] + 1)]:
        fehler.append("Folgeseite nicht bei 2602702")
    # Einzeldatei: nur eine Rechnung
    einzel = os.path.join(os.path.dirname(pfad), "einzel.xlsx")
    teil_schreiben(ws, erg[0][0], erg[0][1], einzel)
    if len(abschnitte(openpyxl.load_workbook(einzel).worksheets[0])) != 1:
        fehler.append("Einzeldatei nicht als eine Rechnung erkannt")
    for f in fehler:
        print("FEHLER", f)
    print("OK      erfundene Sammeldatei:", ", ".join(f"{nr or 'ohne Nr.'}{' (Kopie)' if k else ''}" for nr, k in nummern) if not fehler else "")
    return not fehler


def echte_datei(pfad):
    import xl_parser_test
    ws = openpyxl.load_workbook(pfad).worksheets[0]
    erg = aufteilen(ws)
    print(f"{os.path.basename(pfad)}: {len(erg)} Rechnungen", [(v, b, nr, k) for v, b, nr, k in erg])
    ordner = tempfile.mkdtemp()
    ok = True
    for i, (v, b, nr, kopie) in enumerate(erg, 1):
        if kopie:
            continue
        ziel = os.path.join(ordner, f"RE_{nr or 'ohne_Nr_%d' % i}.xlsx")
        teil_schreiben(ws, v, b, ziel)
        ok = xl_parser_test.pruefe(ziel) and ok
    return ok


if __name__ == "__main__":
    ok = selbsttest()
    datei = (sys.argv[1:] or [os.environ.get("XL2E_SAMMEL", "")])[0]
    if datei:
        ok = echte_datei(datei) and ok
    sys.exit(0 if ok else 1)
