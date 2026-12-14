"""Regressionstest für die Einleselogik von XL2E (src/xl2e/modParserXL.bas).

Python-Nachbau der Abläufe aus modParserXL. Er liest die Excel-Rechnungen in
tests/xlsx/ (Blatt PA400_00 aus der BSI-Software) und prüft, ob Warenwert,
Pfand, Nettosumme, MwSt und Rechnungsbetrag mit den Werten der Rechnung
übereinstimmen und ob jede Position Menge x Preis = Betrag erfüllt.

Aufruf:  python tests/xl_parser_test.py [datei.xlsx ...]   (benötigt openpyxl)
Bei Änderungen an modParserXL diese Datei mitziehen.
"""
import glob
import os
import re
import sys

import openpyxl

RE_LS = re.compile(r"Lieferschein:\s+(\d+)\s+vom\s+(\d{1,2}\.\d{1,2}\.\d{4})")
RE_INKL = re.compile(r"\(incl\.\s+(-?[\d.,]+-?)\s+Pfand\)")
RE_SATZ = re.compile(r"([\d,]+)\s*%\s*MwSt")


def zahl(s):
    s = str(s).strip()
    if not s:
        return 0.0
    neg = s.endswith("-") or s.startswith("-")
    v = float(s.strip("-").replace(".", "").replace(",", "."))
    return -v if neg else v


RE_INNERHALB = re.compile(r"^[Zz]ahlbar\s+innerhalb\s+(?:von\s+)?(\d{1,3})\s+Tag")
RE_NACH = re.compile(r"nach\s+(\d{1,3})\s+Tag(?:en)?\b.*f(?:ae|ä)llig")
RE_LORT = re.compile(r"^([^,]+),\s*([^,]*[A-Za-zßäöü][^,]*\d[^,]*)$")
RE_SOFORT = re.compile(r"^[Zz]ahlbar\s+sofort\b")


def zahlungsziel(d, r):
    """Wie modParserXL.ZahlungszielZeile: erste Fristangabe gilt."""
    l = " ".join(d.split())
    if not l or "ziel" in r["kopf"]:
        return False
    m = RE_INNERHALB.search(l) or RE_NACH.search(l)
    if m:
        r["kopf"]["ziel"] = int(m[1])
    elif RE_SOFORT.search(l):
        r["kopf"]["ziel"] = 0
    elif re.search(r"SEPA.*[Ll]astschrift|[Ll]astschrift.*(erhoben|eingezogen|abgebucht)", l):
        r["kopf"]["ziel"] = 0
        r["kopf"]["lastschrift"] = True
        m = re.search(r"nach\s+(\d{1,3})\s+Tag", l)   # "SEPA-Basislastschrift nach 10 Tagen" (ab XL2E 1.42.0)
        if m:
            r["kopf"]["ziel"] = int(m[1])
    else:
        return False
    return True


def txt(ws, r, c):
    v = ws.cell(r, c).value
    return "" if v is None else str(v).strip()


def hatzahl(s):
    return any(ch.isdigit() for ch in s)   # VBA HatZahl: Trennlinien in Spalte L sind kein Betrag


def parse(pfad):
    ws = openpyxl.load_workbook(pfad).worksheets[0]
    r = {"pos": [], "pfand": [], "info": [], "mwst": 0.0, "kopf": {}}
    modus = "kopf"
    seitenende = neueseite = False
    letzte = ws.max_row
    zeile = 1
    while zeile <= letzte:
        A, B, D, G, I, K, L = (txt(ws, zeile, c) for c in (1, 2, 4, 7, 9, 11, 12))
        if seitenende:
            if "Kun-Nr" in I:
                seitenende, neueseite = False, True
                zeile += 1
            zeile += 1
            continue
        if D.upper() == "ÜBERTRAG":
            if neueseite:
                neueseite = False
            else:
                seitenende = True
            zeile += 1
            continue
        if neueseite and B == "Art-Nr":
            zeile += 1
            continue
        if "Kun-Nr" in I and r["kopf"].get("rechnr"):
            neueseite = True
            zeile += 2
            continue
        if "Kun-Nr" in I:
            nr = txt(ws, zeile + 1, 9).split()
            r["kopf"].update(kundennr=nr[0], rechnr=nr[1], datum=txt(ws, zeile + 1, 11))
            zeile += 2          # VBA: z = z + 1, GoTo naechste (+1)
            continue
        if B == "Art-Nr":
            modus = "pos"
        elif B.startswith("LEERGUT-KONTO"):
            modus = "lg"
            zeile += 2          # zweite Überschriftenzeile überspringen; VBA: z = z + 1, GoTo naechste (+1)
            continue
        elif B.startswith("─"):
            if modus == "lg":
                modus = "summen"
            elif modus == "lginfo":
                modus = "pos"
        elif D == "WARENWERT:":
            r["warenwert"] = zahl(L)
            modus = "nach"
        elif G == "Zwischensumme":
            r["pdf_pfand"] = zahl(RE_INKL.search(I)[1])
            r["netto"] = zahl(L)
        elif G.startswith("+") and "MwSt" in G:
            r["satz"] = zahl(RE_SATZ.search(G)[1])
            r["mwst"] += zahl(L)
        elif not L and zahlungsziel(D, r):
            pass
        elif modus == "nach" and D == "NETTOWERT:":
            r["warenwert"] = zahl(L)
        elif modus == "nach" and D and K and L:
            betrag = zahl(L)
            r["pos"].append(("Nachlass" if betrag < 0 else "Ware LS", 1, abs(betrag), betrag))
        elif G.replace(" ", "").replace("-", "").upper() in ("RECHNUNGSBETRAG", "MINUSRECHNUNGSBETRAG", "GUTSCHRIFT"):
            r["brutto"] = zahl(L)
        elif modus in ("pos", "lginfo"):
            m = RE_LS.search(D)
            if m:
                modus = "pos"   # neuer Lieferschein beendet "Leergutrückgabe:"
                if "ls" not in r["kopf"]:
                    r["kopf"].update(ls=m[1], lsdatum=m[2])
                eintrag = f"{m[1]} vom {m[2]}"   # VBA: f_Lieferscheine (ab 1.29.0)
                if B.isdigit() and B != m[1]:
                    eintrag += f" (Auftrag {B})"   # Sofortrechnung: Auftragsnummer in Spalte B (ab XL2E 1.42.0)
                r.setdefault("lieferscheine", []).append(eintrag)
            elif D.startswith("Lieferort:"):
                r["kopf"]["lieferort"] = D[10:].strip()
            elif D == "Leergutrückgabe:":
                modus = "lginfo"
            elif K and L:
                modus = "pos"   # Ware mit Preis/Betrag beendet "Leergutrückgabe:"
                ka, fl, liter = zahl(txt(ws, zeile, 8)), zahl(I), zahl(txt(ws, zeile, 10))
                preis, betrag = zahl(K), zahl(L)
                if betrag < 0 and not B:
                    r["pos"].append(("Nachlass", 1, preis, betrag))
                elif ka and abs(round(abs(ka) * preis, 2) - abs(betrag)) < 0.005:
                    r["pos"].append(("Ware", (-1 if betrag < 0 else 1) * abs(ka), preis, betrag))
                elif liter and abs(round(abs(liter) / 100 * preis, 2) - abs(betrag)) < 0.005:
                    r["pos"].append(("Ware hl", (-1 if betrag < 0 else 1) * abs(liter) / 100, preis, betrag))
                else:
                    r["pos"].append(("Ware ?", ka, preis, betrag))
            elif modus == "pos" and not B and not K and L and D:
                betrag = zahl(L)   # "./. 2,00% Rabatt" unter einer Position
                r["pos"].append(("Nachlass" if betrag < 0 else "Ware LS", 1, abs(betrag), betrag))
            elif B or D or hatzahl(L):
                r["info"].append((modus, B, D))
                if hatzahl(L):
                    r.setdefault("nicht", []).append((zeile, B, D, L))
        elif modus == "nach" and D and "lieferort" not in r["kopf"] and RE_LORT.match(" ".join(D.split())):
            m = RE_LORT.match(" ".join(D.split()))
            r["kopf"].update(lieferort=m[1].strip(), lstrasse=m[2].strip(), lort=m[1].split()[-1])
        elif modus == "nach" and D.startswith("CO2-Mietabrechnung"):
            modus = "co2"
        elif modus == "co2":
            if K and L and B != "Nr":
                tage, satz, betrag = zahl(txt(ws, zeile, 10)) or 1, zahl(K), zahl(L)
                r["pos"].append(("CO2", tage, satz, betrag) if abs(round(tage * satz, 2) - betrag) < 0.005 else ("CO2 ?", tage, satz, betrag))
                r["warenwert"] = r.get("warenwert", 0) + betrag
            elif hatzahl(L) and B != "Nr":
                r.setdefault("nicht", []).append((zeile, B, D, L))
        elif modus == "lg":
            satz = zahl(K)
            if satz:
                lief, zur = zahl(G), zahl(txt(ws, zeile, 8))
                betrag = zahl(L)
                if abs(round((lief - zur) * satz, 2) - betrag) > 0.005:
                    r["info"].append(("FEHLER Pfand", B, betrag))
                for mg in (lief, -zur):
                    if mg:
                        r["pfand"].append((A, B, mg, satz, round(mg * satz, 2)))
            elif hatzahl(L):
                r.setdefault("nicht", []).append((zeile, B, D, L))
        elif modus in ("nach", "summen") and hatzahl(L):
            r.setdefault("nicht", []).append((zeile, B, D, L))   # VBA: abSummen, Betrag ohne Zuordnung
        elif modus in ("nach", "summen") and D:
            r.setdefault("hinweise", []).append(" ".join(D.split()))   # VBA: "Hinweis auf der Rechnung", EntgeltHinweisXL
        zeile += 1
    r["hinweis"] = entgelt_hinweis(r.get("hinweise", []))
    return r


def entgelt_hinweis(zeilen):
    """Wie modParserXL.EntgeltHinweisXL: Satz ab "Es bestehen Vereinbarungen" bis zum Punkt (max. 3 Zeilen)."""
    for i, h in enumerate(zeilen):
        if "es bestehen vereinbarungen" in h.lower() or "bezüglich der entgeltminderung" in h.lower():
            j = i
            while not h.endswith(".") and j < i + 2 and j < len(zeilen) - 1:
                j += 1
                h += " " + zeilen[j]
            return h
    return ""


def pruefe(pfad):
    r = parse(pfad)
    ware = sum(p[3] for p in r["pos"] if p[0] != "Nachlass")
    nachlass = sum(p[3] for p in r["pos"] if p[0] == "Nachlass")
    pfand = sum(p[4] for p in r["pfand"])
    netto = round(ware + nachlass + pfand, 2)
    mwst = round(netto * r.get("satz", 0) / 100 + 1e-9, 2)   # interne Belege (0,00 EUR) ohne MwSt-Zeile
    checks = [("Warenwert", ware + nachlass, r.get("warenwert")), ("Pfand", pfand, r.get("pdf_pfand")),
              ("Netto", netto, r.get("netto")), ("MwSt", mwst, r["mwst"]), ("Brutto", netto + mwst, r.get("brutto"))]
    fehler = [f"{n}: berechnet {a:.2f}, Rechnung {b}" for n, a, b in checks if b is None or abs(a - b) > 0.005]
    fehler += [f"Position ohne passende Menge: {p}" for p in r["pos"] if p[0].endswith("?")]
    fehler += [f"{i}" for i in r["info"] if i[0].startswith("FEHLER")]
    print(("OK    " if not fehler else "FEHLER") + "  " + os.path.basename(pfad), r["kopf"])
    for p in r["pos"]:
        print(f"        {p[0]:8} {p[1]:g} x {p[2]:.2f} = {p[3]:.2f}")
    for p in r["pfand"]:
        print(f"        Pfand {p[0]} {p[1]}: {p[2]:+g} x {p[3]:.2f} = {p[4]:.2f}")
    for n in r.get("nicht", []):
        print(f"        NICHT ZUGEORDNET (Warnung in VBA): Zeile {n[0]} {n[1]} {n[2]} | Betrag {n[3]}")
    if len(r.get("lieferscheine", [])) > 1 or any("Auftrag" in x for x in r.get("lieferscheine", [])):
        print("        Lieferscheine: " + "; ".join(r["lieferscheine"]))
    if r["hinweis"]:
        print("        Hinweis AAK: " + r["hinweis"])
    for f in fehler:
        print("        " + f)
    return not fehler


if __name__ == "__main__":
    dateien = sys.argv[1:] or sorted(glob.glob(os.path.join(os.path.dirname(__file__), "xlsx", "*.xlsx")))
    sys.exit(0 if all([pruefe(d) for d in dateien]) else 1)
