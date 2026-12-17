"""TXT2E: Gutschrift als Textdatei lesen (Nachbau von modGutschrift in Python).

Prüft mit erfundenen Musterdateien in tests/gutschrift/ (Aufbau wie die
Treueaktion-Gutschriften, Excel "Speichern unter"):
- muster_tab.txt   "Text (Tabstopp-getrennt)", Windows-1252, Abzüge je Liter
- muster_dos.txt   "Text (MS-DOS)", Codepage 850 (EUR-Zeichen als "?"), Abzüge je Kasten
- muster_uni.txt   "Unicode-Text", UTF-16 mit BOM
Erkennung, Kodierung, Anschrift/Schlüssel, Steuernummer, Leistungszeitraum,
Artikel (ohne 0-Zeilen), Abzüge als Nachlass, Summen (Netto + MwSt = Betrag) und
der Drucktext für das PDF (keine Zeile breiter als 96 Zeichen).

Echte Gutschriften (Kundendaten, nicht im Repository): Pfade in der
Umgebungsvariablen TXT2E_GUTSCHRIFT (mit ; getrennt), dann werden sie zusätzlich
geprüft.

Aufruf:  python tests/gutschrift_test.py
"""
import calendar
import os
import re
import sys

HIER = os.path.dirname(os.path.abspath(__file__))
MONATE = "januar,februar,märz,april,mai,juni,juli,august,september,oktober,november,dezember".split(",")
DRUCKBREITE = 96


def lesen(pfad):
    b = open(pfad, "rb").read()
    if b[:2] == b"\xff\xfe":
        t = b.decode("utf-16")
    elif b[:3] == b"\xef\xbb\xbf":
        t = b[3:].decode("utf-8")
    else:
        ansi = sum(b.count(x) for x in (0xE4, 0xF6, 0xFC, 0xDF, 0xC4, 0xD6, 0xDC))
        oem = sum(b.count(x) for x in (0x84, 0x94, 0x81, 0xE1, 0x8E, 0x99, 0x9A))
        t = b.decode("cp850" if oem > ansi else "cp1252", errors="replace")
    return t.lstrip("﻿")


def zeilen(t):
    t = t.replace("\r\n", "\n").replace("\r", "\n")
    erg, zellen, s, inq, i = [], [], "", False, 0
    while i < len(t):
        ch = t[i]
        if inq:
            if ch == '"':
                if t[i + 1:i + 2] == '"':
                    s += '"'
                    i += 1
                else:
                    inq = False
            else:
                s += ch
        elif ch == '"' and s == "":
            inq = True
        elif ch == "\t":
            zellen.append(s)
            s = ""
        elif ch == "\n":
            zellen.append(s)
            erg.append(zellen)
            zellen, s = [], ""
        else:
            s += ch
        i += 1
    if s or zellen:
        zellen.append(s)
        erg.append(zellen)
    return erg


def zelle(z, i):
    return z[i].replace("\xa0", " ").strip() if 0 <= i < len(z) else ""


def leer1(s):
    return " ".join(s.replace("\t", " ").split())


def zeilentext(z):
    return leer1(" ".join(zelle(z, i) for i in range(len(z)) if zelle(z, i)))


def ist_gutschrift(t):
    return "\t" in t and re.search(r"(^|\n)\s*Gutschrift\s*-?\s*Nr", t) and re.search(r"(^|\n)\s*Artikel\t", t)


def zahl(s):
    s = s.strip()
    neg = s.endswith("-") or s.startswith("-")
    s = s.strip("-").replace(".", "").replace(",", ".")
    v = round(float(s), 4)
    return -v if neg else v


def betrag(s):
    s = s.replace("€", "").replace("?", "").replace("EUR", "").replace(" ", "")
    if s == "-":
        return 0.0
    if re.fullmatch(r"-?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?-?", s):
        return zahl(s)
    return None


def letzter(z):
    for i in range(len(z) - 1, 0, -1):
        if "%" not in zelle(z, i):
            v = betrag(zelle(z, i))
            if v is not None:
                return v
    return None


def wert(s):
    s = leer1(s)
    if s.endswith("?") and re.fullmatch(r"(-|-?[\d.]+,\d+)\s*\?", s):
        s = s[:-1] + "€"
    return s


def kfm(x):
    return float(int(abs(x) * 100 + 0.5 + 1e-9)) / 100 * (1 if x >= 0 else -1)


def parse(t):
    r = dict(pos=[], nachlass=[], warnungen=[], nr="", datum=None, stnr="", zeitraum=None)
    phase, imAn, adr = 0, False, []
    spM = spP = spB = 0
    ww, hatww, rest = 0.0, False, ""
    for z in zeilen(t):
        c0, txt = zelle(z, 0), zeilentext(z)
        if phase == 0:
            if c0 == "An" and txt == "An":
                imAn = True
            elif imAn and c0:
                adr.append(c0)
            elif imAn and not txt:
                if adr:
                    imAn = False
            elif c0 == "Artikel":
                for i in range(1, len(z)):
                    h = zelle(z, i)
                    if h.startswith(("Kasten", "Menge", "Anzahl")):
                        spM = i
                    elif h.startswith("Preis"):
                        spP = i
                    elif h.startswith("Betrag"):
                        spB = i
                phase = 1
            else:
                imAn = False                    # Zeile ohne Text links (Datum, Steuernummer) beendet die Anschrift
                m = re.search(r",\s*(\d{1,2}\.\d{1,2}\.\d{4})", txt)
                if m and not r["datum"]:
                    r["datum"] = m[1]
                m = re.search(r"Steuer\s*-?\s*Nr\.?\s*:?\s*(\d[\d/ ]{6,}\d)", txt)
                if m:
                    r["stnr"] = m[1].strip()
                m = re.match(r"^Gutschrift\s*-?\s*Nr\.?\s*:?\s*(.*)$", txt)
                if m:
                    r["nr"] = m[1].strip()
                if txt.lower().startswith("gutschrift für"):
                    m = re.search(r"([A-Za-zä]+)\s+(\d{4})\s*$", txt) or re.search(r"([A-Za-zä]+)\s+(\d{4})", txt)
                    if m and m[1].lower() in MONATE:
                        mo, j = MONATE.index(m[1].lower()) + 1, int(m[2])
                        r["zeitraum"] = (f"01.{mo:02d}.{j}", f"{calendar.monthrange(j, mo)[1]:02d}.{mo:02d}.{j}")
        elif phase == 1:
            if not c0:
                continue
            if c0.lower().startswith("warenwert"):
                b = letzter(z)
                if b is not None:
                    ww += b
                    hatww = True
            elif c0.startswith("./."):
                b = letzter(z)
                if not b:
                    continue
                bez = leer1(c0[3:])
                mitte = [wert(zelle(z, i)) for i in range(1, len(z)) if zelle(z, i)][:-1]
                erw = None
                if "skonto" in bez.lower() and len(mitte) == 2:
                    a = betrag(mitte[0])
                    m = re.search(r"(\d+(?:,\d+)?)\s*%", mitte[1])
                    bez += f" {m[1]} % auf {a:,.2f} EUR".replace(",", "X").replace(".", ",").replace("X", ".")
                    erw = kfm(a * zahl(m[1]) / 100)
                elif len(mitte) == 2:
                    a = zahl(re.match(r"-?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?", mitte[0])[0])
                    p = betrag(mitte[1])
                    bez += f" {mitte[0]} x {mitte[1].replace('€', '').replace(' ', '')} EUR"
                    erw = kfm(a * p)
                if erw is not None and abs(erw - b) > 0.001:
                    r["warnungen"].append(f"{bez}: berechnet {erw}, laut Beleg {b}")
                r["nachlass"].append((bez, b))
            elif c0.lower() == "zwischensumme":
                r["netto"] = letzter(z)
            elif "mwst" in c0.lower():
                r["mwst"] = letzter(z)
                m = re.search(r"(\d{1,2}(?:,\d+)?)\s*%", c0)
                r["satz"] = zahl(m[1]) if m else 19
            elif c0.lower() in ("gutschrift", "gutschriftsbetrag"):
                r["brutto"] = letzter(z)
                phase = 2
            else:
                b = betrag(zelle(z, spB)) if spB else None
                if b is None:
                    b = letzter(z)
                m = re.match(r"^(-?[\d.]*\d(?:,\d+)?)\s*([A-Za-z]*)", zelle(z, spM))
                menge = zahl(m[1]) if m else 0
                einh = {"ka": "XCR", "fa": "XKG"}.get(m[2].lower(), "C62") if m else "C62"
                preis = betrag(zelle(z, spP)) or 0
                if b is None or (menge == 0 and b == 0):
                    continue
                r["pos"].append((leer1(c0), menge, einh, preis, b))
        else:
            if txt:
                rest += txt + "\n"
    assert phase == 2, "Endbetrag nicht gefunden"
    # Anschrift
    p = next((i for i in range(len(adr) - 1, -1, -1) if re.match(r"^(\d{4,5})\s+(.+)$", leer1(adr[i]))), None)
    m = re.match(r"^(\d{4,5})\s+(.+)$", leer1(adr[p]))
    r["plz"], r["ort"] = ("0" + m[1])[-5:], m[2].strip()
    r["strasse"] = leer1(adr[p - 1]) if p >= 2 else ""
    r["name"] = leer1(" ".join(adr[:p - 1] if p >= 2 else adr[:p]))
    r["hinweis"] = "Es bestehen Vereinbarungen" in rest
    if hatww and abs(ww - sum(x[4] for x in r["pos"])) > 0.001:
        r["warnungen"].append(f"Warenwert {ww} <> Artikel {sum(x[4] for x in r['pos'])}")
    return r


def summen_ok(r):
    ware = sum(x[4] for x in r["pos"])
    netto = round(ware - sum(x[1] for x in r["nachlass"]), 2)
    mwst = kfm(netto * r["satz"] / 100)
    fehler = []
    for bez, menge, _, preis, b in r["pos"]:
        if abs(kfm(menge * preis) - b) > 0.001:
            fehler.append(f"{bez}: {menge} x {preis} <> {b}")
    if abs(netto - r["netto"]) > 0.001:
        fehler.append(f"Netto {netto} <> {r['netto']}")
    if abs(mwst - r["mwst"]) > 0.001:
        fehler.append(f"MwSt {mwst} <> {r['mwst']}")
    if abs(netto + mwst - r["brutto"]) > 0.001:
        fehler.append(f"Betrag {netto + mwst} <> {r['brutto']}")
    return fehler


def drucktext(t, nr="", zeitraum=""):
    """Nachbau von GutschriftDruckText (Text für das PDF)."""
    zs = zeilen(t)
    start = next(i for i, z in enumerate(zs) if zelle(z, 0) == "Artikel")
    maxsp = max(len(z) - 1 for z in zs[start:])
    breite = [0] * (maxsp + 1)
    for z in zs[start:]:
        for i in range(1, len(z)):
            w = wert(zelle(z, i))
            if w and len(w) + 2 > breite[i]:
                breite[i] = len(w) + 2
        if zelle(z, 0).lower() == "gutschrift":
            break
    nb = max(30, DRUCKBREITE - sum(breite[1:]))
    out, phase, leer = [], 0, 0
    for z in zs:
        c0, txt = zelle(z, 0), zeilentext(z)
        if not txt:
            leer += 1
            if leer <= 2:
                out.append("")
            continue
        leer = 0
        if phase == 0 and c0 == "Artikel":
            phase = 1
        if phase == 0:
            if c0 == "An" and txt == "An":
                continue
            if re.match(r"^Gutschrift\s*-?\s*Nr", txt):
                out.append("Gutschrift Nr. " + nr)
            elif "lieferdatum" in txt.lower() and not c0:
                if zeitraum:
                    out.append(("Leistungszeitraum: " + zeitraum).rjust(DRUCKBREITE))
            elif not c0:
                out.append(txt.rjust(DRUCKBREITE))
            else:
                out.append(txt)
        elif phase == 1:
            s = ""
            if c0:
                teile = c0.split("\n")
                out += [leer1(x)[:DRUCKBREITE] for x in teile[:-1]]
                s = leer1(teile[-1])[:nb - 1]
            s = s.ljust(nb)
            for i in range(1, maxsp + 1):
                w = wert(zelle(z, i)) if i < len(z) else ""
                s += w.rjust(breite[i]) if breite[i] else ""
            out.append(s.rstrip())
            if c0.lower() == "gutschrift":
                phase = 2
        else:
            out.append(txt)
    return out


def pruefe(pfad, erwartet=None):
    t = lesen(pfad)
    assert ist_gutschrift(t), f"{pfad}: nicht als Gutschrift erkannt"
    r = parse(t)
    f = summen_ok(r)
    assert not f, f"{pfad}: {f}"
    assert not r["warnungen"], f"{pfad}: {r['warnungen']}"
    druck = drucktext(t, r["nr"], " - ".join(r["zeitraum"] or ()))
    zu_breit = [z for z in druck if len(z) > DRUCKBREITE]
    assert not zu_breit, f"{pfad}: Drucktext breiter als {DRUCKBREITE} Zeichen: {zu_breit}"
    if os.environ.get("TXT2E_DRUCK"):
        print("\n".join(druck))
    if erwartet:
        for k, v in erwartet.items():
            ist = len(r[k]) if k in ("pos", "nachlass") else r[k]
            assert ist == v, f"{pfad}: {k} = {ist!r}, erwartet {v!r}"
    print(f"OK  {os.path.basename(pfad)}: {r['name']}, {len(r['pos'])} Artikel, {len(r['nachlass'])} Abzüge, "
          f"netto {r['netto']:.2f} + MwSt {r['mwst']:.2f} = {r['brutto']:.2f}, Zeitraum {r['zeitraum']}, StNr {r['stnr']}")
    return r


def main():
    d = os.path.join(HIER, "gutschrift")
    soll = dict(name="Getränkemarkt Muster GmbH & Co. KG", strasse="Musterweg 1", plz="01234", ort="Musterstadt OT Beispiel",
                stnr="111/222/33333", zeitraum=("01.11.2026", "30.11.2026"), nr="", hinweis=True)
    pruefe(os.path.join(d, "muster_tab.txt"), dict(soll, pos=3, nachlass=4, brutto=370.69))
    pruefe(os.path.join(d, "muster_dos.txt"), dict(soll, pos=3, nachlass=3, brutto=320.99, nr="GS-2026-0007"))
    pruefe(os.path.join(d, "muster_uni.txt"), dict(soll, pos=3, nachlass=4, brutto=370.69))
    assert not ist_gutschrift(lesen(os.path.join(HIER, "spool", "L400_muster")) if os.path.exists(os.path.join(HIER, "spool", "L400_muster")) else "")
    for p in filter(None, os.environ.get("TXT2E_GUTSCHRIFT", "").split(";")):
        pruefe(p)
    print("Alle Gutschrift-Tests bestanden.")


if __name__ == "__main__":
    try:
        main()
    except AssertionError as e:
        print("FEHLER", e)
        sys.exit(1)
