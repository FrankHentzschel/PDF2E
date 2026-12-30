"""Regressionstest für die Einleselogik von modParserBSI.

Python-Nachbau der Suchmuster und Abläufe aus src/pdf2e/modParserBSI.bas. Er liest
die pdftotext-Ausgaben in tests/pdftotext/ und prüft, ob Warenwert, Pfand,
Nettosumme, MwSt und Rechnungsbetrag mit den Werten im PDF übereinstimmen.

Aufruf:  python tests/parser_test.py [datei.txt ...]
Ohne Argumente werden alle Dateien in tests/pdftotext/ geprüft.
Bei Änderungen an den Suchmustern in VBA diese Datei mitziehen.
"""
import glob
import os
import re
import sys

RE_KOPF = re.compile(r"(\d+)\s+(\d{5,})\s+(\d{1,2}\.\d{1,2}\.\d{4})\s*$")   # Kunde, RE-Nr., Datum (auch "8.11.2026")
RE_LS = re.compile(r"^\s*\d+\s+Lieferschein:\s+(\d+)\s+vom\s+(\d{1,2}\.\d{1,2}\.\d{4})")
# "1034927 Liefertag: 3.12.2026 Nr:    27630    4000" (RE 2625576): Datum, Lieferschein-Nr.
RE_LT = re.compile(r"^\s*(?:\d+\s+)?Liefertag:\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+(?:Lf-)?Nr:\s+(\d+)")
# Layout mit Spalten Flaschen/Liter (RE 2625469 u. a.), Positionen aus pdftotext -raw
RE_POS_FL = re.compile(r"^\s*(\d+)\s+(.+?)\s+(\d[\d.]*-?)\s+((?:\d[\d.]*-?\s+)?[\d.]*\d,\d{3}-?)\s+([\d.]*\d,\d{2,3})\s+([\d.]*\d,\d{2}-?)(?:\s*\*)?\s*$")
RE_LG_FL = re.compile(r"^\s*(\d{1,5})\s+(.+?)\s+((?:-?\d[\d.]*-?\s+)*)(-?\d+-?)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
RE_LG0_FL = re.compile(r"^\s*(\d{1,5})\s+(.+?)\s+((?:-?\d[\d.]*-?\s+)*-?\d[\d.]*-?)\s+(\d+,\d{2})\s*$")
RE_VERG = re.compile(r"^\s*(\D.*?)\s+([\d.]*\d(?:,\d+)?-?)\s*(hl|Ka)\s+([\d.]*\d,\d{2}-?)\s+([\d.]*\d,\d{2}-?)\s*$")
RE_SKONTO_FL = re.compile(r"^\s*(\S+)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2}-?)\s*EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
RE_CO2 = re.compile(r"^\s*(\d+)\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+(?:(\d{1,2}\.\d{1,2}\.\d{4})\s+)?(\d{1,2}\.\d{1,2}\.\d{4})\s*-\s*(\d{1,2}\.\d{1,2}\.\d{4})\s+(\d+)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
RE_POS = re.compile(r"^\s*(\d+)\s+(.+?)\s+(\d+-?)\s+(?:([\d.,]+)\s+)?([\d.,]+)\s+([\d.,]+-?)(?:\s*\*)?\s*$")
RE_AKT = re.compile(r"^\s*Aktion\s+(.+?)\s+(\d+)\s+Ka/F\s+([\d.,]+)\s+([\d.,]+)-\s*$")
# Prozent-Nachlass über WARENWERT (im Warenwert schon abgezogen), z. B.
# "Aktion  Eigenbier Flasche  368,00 EU  7,00  25,76-" (RE 2604587): Art, Text, Basis, Prozent, Betrag
RE_AKT_PROZ = re.compile(r"^\s*([^\d\s]\S*)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2})\s+EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2})-\s*$")
RE_LG = re.compile(r"^\s*(\d{5})\s+(\S+(?: \S+)*)\s{2,}(?:(.*\S)\s+)?(-?\d+-?)\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
# letzte Zahl mit 2 Nachkommastellen, davor ggf. Litersumme ("WARENWERT:  1,350  58,81", RE 2625576)
RE_WW = re.compile(r"WARENWERT:\s+(?:\S+\s+)*([\d.]*\d,\d{2}-?)\s*$")
RE_ZS = re.compile(r"Zwischensumme\s+\(incl\.\s+([\d.,]+-?)\s+Pfand\)\s+([\d.,]+-?)")
RE_ST = re.compile(r"([\d,]+)\s*%\s*MwSt\s+\(auf\s+([\d.,]+-?)\s*\)\s+([\d.,]+-?)")
RE_RB = re.compile(r"RECHNUNGSBETRAG\s+EUR\s+([\d.,]+-?)")
# Minus-Rechnung mit Bruttobeträgen (RE 2603475)
RE_MINUS_RB = re.compile(r"RECHNUNGSBETRAG\s+\(?incl\.\s+([\d.,]+-?)\s+Pfand\)\s+EUR\s+([\d.,]+-?)")
RE_ENTHALTEN = re.compile(r"ENTHALTENE\s+MWSt\.?\s+([\d,]+)\s*%\s*\(aus\s+([\d.,]+-?)\s*\)\s+([\d.,]+-?)")
RE_RUECKWARE = re.compile(r"^(?:\d+\s+)?\*+\s*(?:Rückware|leihweise[^*]*?)\s*\*+$")
# Layout Flaschen/Liter, Veranstaltung (RE 2619917): Stückartikel ohne Liter, Artikel ohne Betrag, gratis
RE_STK_FL = re.compile(r"^\s*(\d+)\s+(.+?)\s+(\d[\d.]*-?)\s+([\d.]*\d,\d{2})\s+([\d.]*\d,\d{2}-?)(?:\s*\*)?\s*$")
RE_OHNE_BETRAG_FL = re.compile(r"^\s*(\d{2,5})\s+(.+?)\s+(\d[\d.]*-?)\s*$")
RE_GRATIS_FL = re.compile(r"^(?:\d+\s+)?\*+\s*gratis\s*\*+\s+([\d.]*\d,\d{2}-?)\s*$")
# Gratisware ohne Preis (Spool, TXT2E 1.5.0): "8003 Gessner Premium 30 l 1 30,000",
# "8000 Gessner Premium 20/0,5 1 20 10,000" -> Position mit Preis 0,00
RE_OHNE_PREIS_FL = re.compile(r"^\s*(\d{2,6})\s+(.+?)\s+(\d[\d.]*-?)((?:\s+\d[\d.]*-?)*)\s+([\d.]*\d,\d{3}-?)\s*$")
# "** gratis **", "001 ** gratis **" ohne Betrag: Vermerk zur Position davor
RE_GRATIS_VERMERK_FL = re.compile(r"^(?:\d+\s+)?\*+\s*gratis\s*\*+$")
RE_RUECKGABE_FL = re.compile(r"^(?:Rückgabe-Datum:\s*[\d.]+|Nr\.?:\s*\d+)$")
# Nachlass auf den Warenwert, z. B. Skonto: Art, Text, Basis, Prozent, Betrag
# Basis und Betrag mit Vorzeichen: auf Minus-Rechnungen "Skonto ... 8,60-EU 2,00 0,17" (RE 2604747, ab 1.65.2)
RE_NACHLASS = re.compile(r"^\s*(\S+)\s+(?:(.*?)\s+)?([\d.]*\d,\d{2}-?)\s*EUR?\s+(\d+,\d{2})\s+([\d.]*\d,\d{2}-?)\s*$")
# ohne Betrag, höchstens Litersumme ("WARENWERT:   30,000", Gratisrechnung RE 2604427): Warenwert 0
RE_WW_LEER = re.compile(r"WARENWERT:\s*(?:[\d.]*\d,\d{3}-?\s*)?$")
RE_IG = re.compile(r"[Ss]teuerfreie\s+(?:innergemeinschaftliche\s+)?Lieferung")
RE_USTID = re.compile(r"^\s*U[Ss][Tt]\s*-?\s*ID(?:\s*-?\s*Nr\.?)?\s*:?\s+([A-Za-z]{2}[\w .-]*\w)\s*$")
RE_NW = re.compile(r"NETTOWERT:\s+([\d.,]+-?)")
RE_SEPA_BETRAG = re.compile(r"Forderung von\s+([\d.,]+)\s+ziehen wir mit einer SEPA-Lastschrift")
RE_SEPA_MANDAT = re.compile(r"^\s*(\S+)\s+und mit der Gl(?:ae|ä)ubiger-ID\s+(\S+)\s+am\s+(\d{1,2}\.\d{1,2}\.\d{4})\s+ein")
RE_FILIALE = re.compile(r"Lieferfiliale:\s*(\d{5})\s+([^,]+?)\s*,\s*(.+?)(?:\s*\*)?\s*$")   # PLZ, Ort, Straße
RE_ARTNR = re.compile(r"^\d{5}\s")
RE_LGREST = re.compile(r"\d+,\d{2}\s+[\d.]*\d,\d{2}-?\s*$")
RE_LG0 = re.compile(r"^\s*(\d{5})\s+(\S+(?: \S+)*)\s{2,}(.*\S)\s+(\d+,\d{2})\s*$")   # ohne Pfandbetrag


def ueberlagern(a, b):
    """Legt zwei Zeilen spaltengenau übereinander; None, wenn sich Zeichen überschneiden."""
    n = max(len(a), len(b))
    a, b = a.ljust(n), b.ljust(n)
    if any(x != " " and y != " " for x, y in zip(a, b)):
        return None
    return "".join(x if x != " " else y for x, y in zip(a, b))


def zahl(s):
    s = s.strip()
    neg = s.endswith("-") or s.startswith("-")
    v = float(s.strip("-").replace(".", "").replace(",", "."))
    return -v if neg else v


def leergut_aufteilen(mitte, diff, ohne_saldo=False):
    """Lieferung und Rücknahme aus den Mengen vor MENGE DIFF. bestimmen.

    mitte: Zahlen zwischen Bezeichnung und MENGE DIFF., also eine Auswahl aus
    ALTER SALDO, LIEFERUNG, ZURÜCK (leere Spalten fehlen) und NEUER SALDO.
    Es gilt LIEFERUNG - ZURÜCK = DIFF und ALT + DIFF = NEU. Gesucht ist die
    eindeutige Zuordnung, die beides erfüllt. Ergebnis (lief, zur) oder None.
    """
    werte = [zahl(t) for t in mitte.split()] if mitte else []
    if not werte:
        return None
    if ohne_saldo:
        # Leergut-Konto ohne ALTER/NEUER SALDO (Barverkauf, RE 2600013): nur LIEFERUNG, ZURÜCK
        if len(werte) > 2:
            return None
        loesungen = set()
        for maske in (1, 2, 3):
            if bin(maske).count("1") != len(werte):
                continue
            it = iter(werte)
            lief, zur = [next(it) if maske & (1 << k) else 0.0 for k in range(2)]
            if abs(lief - zur - diff) < 1e-9:
                loesungen.add((lief, zur))
        return loesungen.pop() if len(loesungen) == 1 else None
    neu, alle = werte[-1], werte[:-1]
    # vorne kann ein Rest der Bezeichnung stehen (Spool: "Fass 30,00 EU 1  37 2 39 2"):
    # höchstens 3 Werte vor NEU; ohne eindeutige Lösung vordere Werte weglassen
    for s in range(max(len(alle) - 3, 0), len(alle)):
        vorne = alle[s:]
        loesungen = set()
        for maske in range(8):                      # Bit 0 = ALT, 1 = LIEF, 2 = ZUR
            if bin(maske).count("1") != len(vorne):
                continue
            it = iter(vorne)
            alt, lief, zur = [next(it) if maske & (1 << k) else 0.0 for k in range(3)]
            if abs(lief - zur - diff) < 1e-9 and abs(alt + diff - neu) < 1e-9:
                loesungen.add((lief, zur))
        if len(loesungen) == 1:
            return loesungen.pop()
    # NEUER SALDO 0 druckt BSI leer (Saalfeld RE 2626888: "15 ... 1 2 3 1- 1,50 1,50-"):
    # alle Werte sind ALT, LIEF, ZUR, und es gilt ALT + DIFF = 0
    for s in range(max(len(werte) - 3, 0), len(werte)):
        vorne = werte[s:]
        loesungen = set()
        for maske in range(8):
            if bin(maske).count("1") != len(vorne):
                continue
            it = iter(vorne)
            alt, lief, zur = [next(it) if maske & (1 << k) else 0.0 for k in range(3)]
            if abs(lief - zur - diff) < 1e-9 and abs(alt + diff) < 1e-9:
                loesungen.add((lief, zur))
        if len(loesungen) == 1:
            return loesungen.pop()
    return None


def ist_flaschen_liter(text):
    z = next((z for z in text.split("\n") if "ARTNR" in z and "BEZEICHNUNG" in z), "")
    return "flaschen" in z.lower() and "liter" in z.lower()      # auch "FASS/KA FLASCHEN LITER" (Spool)


RE_PACK = re.compile(r"(\d{1,2})\s*[/x]\s*0?,\d")


def teil_kasten(m, menge, betrag):
    """Nachbau TeilKasten: Menge bei Teil eines Kastens (10 von 20 Flaschen = 0,5)."""
    preis = zahl(m[5])
    t = m[4].split()
    fl = abs(zahl(t[0])) if len(t) >= 2 else abs(menge)
    mp = RE_PACK.search(m[2])
    for gr in ([int(mp[1])] if mp else [20, 24, 12, 6, 30, 10]):
        if fl and gr:
            k = round(fl / gr, 4) * (-1 if betrag < 0 or menge < 0 else 1)
            if abs(kfm(k * preis) - betrag) < 0.005:
                return k
    return menge


def parse(text, fl=False):
    """fl=True: Text ist die -raw-Ausgabe des Layouts Flaschen/Liter (Mustern wie VBA mit rumpf)."""
    re_pos = RE_POS_FL if fl else RE_POS
    re_lg = RE_LG_FL if fl else RE_LG
    letzte = ""
    r = {"ware": 0.0, "pfand": 0.0, "mwst": 0.0, "satz": None, "zeilenfehler": [], "warnungen": [], "pfandzeilen": [],
         "nachlaesse": [], "zeilen": [], "brutto": False}
    modus = "pos"
    lg_offen = ""   # unvollständige Leergutzeile (Rohzeile mit Einrückung)
    lg_rueckgabe = False

    def lg_abschliessen():
        nonlocal lg_offen
        if lg_offen and not RE_ARTNR.match(lg_offen.strip()):
            r["warnungen"].append("Leergutzeile nicht zugeordnet: " + lg_offen.strip())
        elif lg_offen:
            m = RE_LG0.match(lg_offen)
            if m:
                pfand_ohne_differenz(m)
        lg_offen = ""

    def pfand_ohne_differenz(m):
        """Zeile ohne Pfandbetrag: Lieferung = Rückgabe ergibt trotzdem zwei Positionen."""
        teile = leergut_aufteilen(m[3], 0.0, r.get("lg_ohne_saldo", False))
        if teile is None:
            r["warnungen"].append("Leergut ohne Pfandbetrag nicht auswertbar: " + m[0].strip())
            return
        lief, zur = teile
        satz = zahl(m[4])
        for mg in (lief, -zur):
            if mg:
                r["pfand"] += round(mg * satz, 2)
                r["pfandzeilen"].append((m[1], mg, satz))
                r["zeilen"].append(("Pfand", mg, satz, round(mg * satz, 2)))

    def pfand(m):
        menge, satz, betrag = zahl(m[4]), zahl(m[5]), zahl(m[6])
        if abs(round(menge * satz, 2) - betrag) > 0.005:
            r["zeilenfehler"].append(m[0].strip())
        teile = leergut_aufteilen(m[3], menge, r.get("lg_ohne_saldo", False))
        if teile is None:
            r["warnungen"].append("Pfand nicht aufteilbar: " + m[0].strip())
            r["pfand"] += betrag
            r["zeilen"].append(("Pfand", menge, satz, betrag))
            return
        lief, zur = teile
        for mg in (lief, -zur):
            if mg:
                r["pfand"] += round(mg * satz, 2)
                r["pfandzeilen"].append((m[1], mg, satz))
                r["zeilen"].append(("Pfand", mg, satz, round(mg * satz, 2)))

    for seite in text.split("\f"):
        zeilen = seite.split("\n")
        start = next((i + 1 for i, z in enumerate(zeilen) if "ARTNR" in z and "BEZEICHNUNG" in z), None)
        if start is None:
            continue
        for l in zeilen[start:]:
            s = l.strip()
            if not s:
                continue
            vorher, letzte = letzte, ""
            if s[0] in "─═" or not s.replace("_", "").replace("=", "").replace("-", ""):   # auch "____", "====" (RE 2625576)
                lg_abschliessen()
                lg_rueckgabe = False
                continue
            if s.startswith("ÜBERTRAG"):
                continue
            if s.startswith("LEERGUT-KONTO"):
                modus = "lg"
                r["lg_konto"] = True
                r["lg_ohne_saldo"] = not any(w in s for w in ("SALDO", "ALTER", "NEUER"))
                continue
            if modus == "lg" and (s.startswith("SALDO") or s.startswith("LIEFERUNG")):
                continue
            m = RE_LS.match(l)
            if m:
                r.setdefault("lieferscheine", []).append((m[1], m[2]))
                continue
            m = RE_LT.match(l)
            if m:
                r.setdefault("lieferscheine", []).append((m[2], m[1]))
                continue
            m = RE_AKT.match(l)
            if m:
                r["ware"] -= zahl(m[4])
                continue
            m = RE_AKT_PROZ.match(l) if modus == "pos" else None
            if m:
                basis, proz, betrag = zahl(m[3]), zahl(m[4]), zahl(m[5])
                r["ware"] -= betrag
                r["nachlaesse"].append((m[1], basis, proz, betrag))
                if abs(round(basis * proz / 100 + 1e-9, 2) - betrag) > 0.005:
                    r["warnungen"].append("Aktion Prozent x Basis: " + s)
                continue
            m = RE_WW.search(l)
            if m:
                r["pdf_warenwert"] = r["ww_zeile"] = zahl(m[1])
                modus = "summen"
                continue
            if RE_WW_LEER.search(l):
                r["pdf_warenwert"] = 0.0
                modus = "summen"
                continue
            if RE_IG.search(l):
                r["ig"] = True
                continue
            m = RE_USTID.match(l)
            if m:
                r["ustid"] = re.sub(r"[ .\-/]", "", m[1]).upper()
                continue
            m = RE_ZS.search(l)
            if m:
                r["pdf_pfand"], r["pdf_netto"] = zahl(m[1]), zahl(m[2])
                continue
            m = RE_ST.search(l)
            if m:
                r["satz"] = zahl(m[1])
                r["mwst"] += zahl(m[3])
                continue
            m = RE_MINUS_RB.search(l)
            if m:
                r["pdf_pfand"], r["pdf_brutto"] = zahl(m[1]), zahl(m[2])
                continue
            m = RE_ENTHALTEN.search(l)
            if m:
                r["satz"] = zahl(m[1])
                r["mwst"] += zahl(m[3])
                r["brutto"] = True
                continue
            m = RE_RB.search(l)
            if m:
                r["pdf_brutto"] = zahl(m[1])
                continue
            if modus == "summen" and fl and (m := RE_SKONTO_FL.match(l)):
                basis, proz, wert = zahl(m[3]), zahl(m[4]), zahl(m[5])
                r["ware"] += wert
                r["nachlaesse"].append((m[1], basis, proz, wert))
                if abs(kfm(abs(basis) * proz / 100) - abs(wert)) > 0.005:
                    r["warnungen"].append("Skonto Prozent x Basis: " + s)
                if abs(basis - r.get("pdf_warenwert", 0)) > 0.005 and abs(basis - r.get("ww_zeile", 0)) > 0.005 \
                        and abs(basis - r.get("nurware", 0)) > 0.005:   # ab 1.37.1: Summe der Warenpositionen (RE 2606989)
                    r["warnungen"].append("Skonto Basis <> Warenwert: " + s)
                r["pdf_warenwert"] = round(r["pdf_warenwert"] + wert, 2)
                continue
            if modus == "summen":
                m = RE_NACHLASS.match(l) if not fl else None
                if m:
                    basis, proz, betrag = zahl(m[3]), zahl(m[4]), -zahl(m[5])   # betrag > 0 = Nachlass
                    r["ware"] -= betrag
                    r["nachlaesse"].append((m[1], basis, proz, betrag))
                    if abs(round(abs(basis) * proz / 100 + 1e-9, 2) - abs(betrag)) > 0.005:
                        r["warnungen"].append("Nachlass Prozent x Basis: " + s)
                    if abs(basis - r.get("pdf_warenwert", 0)) > 0.005 and abs(basis - r.get("ww_zeile", 0)) > 0.005 \
                            and abs(basis - r.get("nurware", 0)) > 0.005:   # ab 1.57.6: Basis vor Aktion (RE 2604587)
                        r["warnungen"].append("Nachlass Basis <> Warenwert: " + s)
                    if fl:
                        r["pdf_warenwert"] = round(r["pdf_warenwert"] - betrag, 2)
                    continue
                if fl:
                    m = RE_VERG.match(l)
                    if m:
                        hl, satz, wert = zahl(m[2]), zahl(m[4]), zahl(m[5])
                        r["ware"] += wert
                        r["nachlaesse"].append((m[1], hl, satz, wert))
                        r["pdf_warenwert"] = round(r["pdf_warenwert"] + wert, 2)
                        if abs(abs(kfm(hl * satz)) - abs(wert)) > 0.005:
                            r["warnungen"].append("Vergütung hl x Satz: " + s)
                        letzte = "Nachlass"
                        continue
                    m = RE_CO2.match(l)
                    if m:
                        tage, satz, betrag = zahl(m[6]), zahl(m[7]), zahl(m[8])
                        r["ware"] += betrag
                        r["zeilen"].append(("CO2", tage, satz, betrag))
                        r["pdf_warenwert"] = round(r["pdf_warenwert"] + betrag, 2)
                        if abs(round(tage * satz, 2) - betrag) > 0.005:
                            r["zeilenfehler"].append(s)
                        continue
                    if s.startswith("CO2-Mietabrechnung:") or s.startswith("FlascheNr"):
                        continue
                m = RE_NW.search(l)
                if m:
                    r["pdf_warenwert"] = zahl(m[1])
                    continue
            m = RE_SEPA_BETRAG.search(l)
            if m:
                r["sepa_betrag"] = zahl(m[1])
                continue
            m = RE_SEPA_MANDAT.match(l)
            if m:
                r["sepa"] = (m[1], m[2], m[3])
                continue
            if RE_RUECKWARE.match(s):
                continue
            if modus == "pos" and s == "Leergutrückgabe:":
                lg_rueckgabe = True
                continue
            if modus == "pos" and fl and (m := RE_VERG.match(l)):
                # Vergütung unter einer Position, im WARENWERT schon abgezogen (RE 2623955)
                menge, satz, wert = zahl(m[2]), zahl(m[4]), zahl(m[5])
                r["ware"] += wert
                r["nachlaesse"].append((m[1], menge, satz, wert))
                if abs(abs(kfm(menge * satz)) - abs(wert)) > 0.005:
                    r["warnungen"].append("Vergütung Menge x Satz: " + s)
                letzte = "Nachlass"
                continue
            if modus == "pos":
                m = re_pos.match(l)
                if m:
                    menge, preis, betrag = zahl(m[3]), zahl(m[5]), zahl(m[6])
                    if betrag < 0 and menge > 0:
                        menge = -menge          # Rückware
                    elif betrag > 0 and menge < 0:
                        menge = -menge          # Rückware in Minus-Rechnung (RE 2607368)
                    if fl and abs(round(menge * preis, 2) - betrag) > 0.005:
                        liter = abs(zahl(m[4].split()[-1])) / 100 * (1 if menge > 0 else -1)   # Fassbier: Preis je hl
                        if abs(kfm(liter * preis) - betrag) < 0.005:
                            menge = liter
                        else:
                            menge = teil_kasten(m, menge, betrag)
                    r["ware"] += betrag
                    r["nurware"] = round(r.get("nurware", 0) + betrag, 2)
                    r["zeilen"].append(("Ware", menge, preis, betrag))
                    if abs(kfm(menge * preis) - betrag) > 0.005:
                        r["zeilenfehler"].append(s)
                    letzte = "Ware"
                    continue
                if lg_rueckgabe and RE_ARTNR.match(s):
                    continue
                if lg_rueckgabe and (s.startswith("Nr:") or s.startswith("Nr.:")):
                    continue
                if fl:
                    m = RE_STK_FL.match(l)          # "8821 Doppelspüle 2 27,00 54,00", "712 CO2-Flasche 10 kg 1 28,00 28,00"
                    if m:
                        menge, preis, betrag = zahl(m[3]), zahl(m[4]), zahl(m[5])
                        if betrag < 0 and menge > 0:
                            menge = -menge
                        elif betrag > 0 and menge < 0:
                            menge = -menge
                        r["ware"] += betrag
                        r["nurware"] = round(r.get("nurware", 0) + betrag, 2)
                        r["zeilen"].append(("Ware", menge, preis, betrag))
                        if abs(round(menge * preis, 2) - betrag) > 0.005:
                            r["zeilenfehler"].append(s)
                        letzte = "Ware"
                        continue
                    m = RE_OHNE_PREIS_FL.match(l)   # Gratisware "8003 Gessner Premium 30 l 1 30,000": Preis 0,00
                    if m:
                        menge = zahl(m[3])
                        r["zeilen"].append(("Ware", menge, 0.0, 0.0))
                        r.setdefault("gratis", []).append(s)
                        letzte = "Ware"
                        continue
                    if RE_GRATIS_VERMERK_FL.match(s):   # "** gratis **" ohne Betrag: an die Bezeichnung
                        r.setdefault("folgezeilen", []).append("(gratis)")
                        letzte = vorher
                        continue
                    m = RE_GRATIS_FL.match(s)       # "001 ** gratis ** 48,45-": Nachlass auf Belegebene
                    if m:
                        wert = zahl(m[1])
                        r["ware"] += wert
                        r["nachlaesse"].append(("gratis", 1, -wert, wert))
                        continue
                    if RE_RUECKGABE_FL.match(s):    # "Rückgabe-Datum: 14.08.26", "Nr: 416215"
                        continue
                    if RE_OHNE_BETRAG_FL.match(s):  # Leihgerät, Ausgabe, Rückgabe ohne Betrag: nur Info
                        r.setdefault("ohne_betrag", []).append(s)
                        letzte = "OhneBetrag"
                        continue
            elif modus == "lg":
                m = re_lg.match(l)
                if m:
                    lg_abschliessen()
                    pfand(m)
                    continue
                if fl:
                    m = RE_LG0_FL.match(l)
                    if m:
                        pfand_ohne_differenz(m)
                        continue
                # pdftotext (Xpdf, Windows) verteilt eine Leergutzeile teils auf zwei
                # Zeilen, der Teil mit dem Pfandbetrag steht dabei VOR der Artikelnummer.
                # Beide Teile spaltengenau übereinanderlegen.
                if lg_offen:
                    z = ueberlagern(lg_offen, l)
                    if z is not None:
                        m = RE_LG.match(z)
                        if m:
                            lg_offen = ""
                            pfand(m)
                            continue
                if RE_ARTNR.match(s) or RE_LGREST.search(s):
                    lg_abschliessen()
                    lg_offen = l
                    continue
            m = RE_BESTELL.match(s)                 # "Be.Nr.: 7100384616" -> Bestellnummer (BT-13)
            if m:
                r.setdefault("bestellnr", m[1])
                continue
            if fl and vorher and not s.endswith(".") and ":" not in s:
                if vorher == "OhneBetrag":
                    r.setdefault("ohne_betrag", []).append(s)   # Zusatzzeile zu einem Artikel ohne Betrag
                else:
                    r.setdefault("folgezeilen", []).append(s)   # an die Bezeichnung angehängt
                letzte = vorher                     # mehrere Folgezeilen ("mit Premix-Anlage", "SLF-BS 131")
                continue
            r.setdefault("nicht", []).append(s)     # in VBA: Protokoll "Nicht übernommen"
    lg_abschliessen()
    if fl and not r.get("lg_konto") and r.get("pdf_pfand"):
        # ohne LEERGUT-KONTO: Pfand nur als Saldo aus der Zwischensumme (Spool, TXT2E)
        r["pfand"] += r["pdf_pfand"]
        r["zeilen"].append(("Pfand", 1 if r["pdf_pfand"] > 0 else -1, abs(r["pdf_pfand"]), r["pdf_pfand"]))
        r["pfand_saldo"] = True
    return r


def kfm(x, stellen=2):
    """Kaufmännisch runden wie RundenKfm/Runden4 in VBA."""
    f = 10 ** stellen
    return (1 if x >= 0 else -1) * int(abs(x) * f + 0.5 + 1e-9) / f


def brutto_in_netto(r):
    """Nachbau von BruttoInNetto (modParserBSI): Nettopreis 4 Stellen, Betrag = Menge x Preis,
    Differenz zur Nettosumme laut Rechnung centweise auf Positionen mit dem größten Rundungsrest."""
    faktor = 1 + r["satz"] / 100
    netto, rest, gesperrt = [], [], []
    for typ, menge, preis, betrag in r["zeilen"]:
        p = kfm(preis / faktor, 4)
        b = kfm(menge * p)
        netto.append([typ, menge, p, b])
        rest.append(betrag / faktor - b)
        gesperrt.append(False)
    summe = round(sum(z[3] for z in netto), 2)
    verteilt = 0
    if "pdf_brutto" in r:
        ziel = round(r["pdf_brutto"] - r["mwst"], 2)
        schritt = 0.01 if ziel > summe else -0.01
        n = round(abs(ziel - summe) * 100)
        if n > len(netto):
            n = 0                       # keine Rundungsdifferenz, nicht verteilen
        while verteilt < n:
            kand = [i for i in range(len(netto)) if not gesperrt[i]]
            if not kand:
                break
            i = max(kand, key=lambda k: rest[k] * (1 if schritt > 0 else -1))
            gesperrt[i] = True
            menge = netto[i][1]
            if menge:
                b = round(netto[i][3] + schritt, 2)
                p = kfm(b / menge, 4)
                if abs(kfm(menge * p) - b) < 0.005:
                    netto[i][2], netto[i][3] = p, b
                    summe = round(summe + schritt, 2)
                    verteilt += 1
    mwst = kfm(summe * r["satz"] / 100)
    rundung = round(r.get("pdf_brutto", summe + mwst) - (summe + mwst), 2)
    return [tuple(z) for z in netto], summe, mwst, rundung


# ---- Tabellen-Layout (BSI WWS, Spalten Pos./ArtNr./.../zzgl. MwSt., RE 2604269) ----
# Mit pdftotext -layout ist der Summenblock verschoben (Xpdf, Windows), deshalb liest
# PDF2E dieses Layout mit pdftotext -raw. Die -raw-Ausgabe liegt in tests/pdftotext_raw/.
EUR = "€"
BETRAG_T = r"(-?[\d.]*\d,\d{2}-?)\s*" + EUR
RE_T_ERKENNUNG = re.compile(r"^\s*Pos\.\s+ArtNr\.\s+Bezeichnung")
RE_T_POSSTART = re.compile(r"^(\d+)\s+(\d+)(?:\s+(.*))?$")
RE_T_WARE = re.compile(r"^(.+?)\s+(-?\d+-?)\s+(?:([\d.,]+)\s+)?(?:([\d.,]+)\s+)?(-?[\d.,]+-?)\s*" + EUR +
                       r"\s+" + BETRAG_T + r"\s+" + BETRAG_T + r"$")
RE_T_LEERGUT = re.compile(r"^Leergutrückgabe:\s*(.*?)\s+(-?\d+-?)(?:\s+(-?\d+-?))?$")
RE_T_WW = re.compile(r"^Summen?\s*/\s*Warenwert\b.*?" + BETRAG_T + r"\s+" + BETRAG_T + r"$")
RE_T_PFAND = re.compile(r"^Pfand\s+" + BETRAG_T + r"(?:\s+" + BETRAG_T + r")?$")
RE_T_STEUER = re.compile(r"^Summe\s+(\d+(?:,\d+)?)\s*%\s*MwSt\.?\s+" + BETRAG_T + r"$")
RE_T_RUNDUNG = re.compile(r"^Rundungsdifferenz\s+MwSt\.?\s+" + BETRAG_T + r"$")
RE_T_RB = re.compile(r"^RECHNUNGSBETRAG\s+" + BETRAG_T + r"$")
RE_T_GLN = re.compile(r"^(?:RE-)?GLN:?\s*(\d[\d ]{11,}\d)$")
RE_T_LIEFERORT = re.compile(r"^(.+?)(?:\s+-\s+Nr\.?:?\s*(\d[\d ]*\d))?\s+GLN\.?:?\s*(\d{13})\s*,\s*(.+?)\s*,\s*"
                            r"(?:([A-Z]{1,3})\s*-\s*)?(\d{4,5})\s+(.+)$")
RE_T_DATUM = re.compile(r"\d{1,2}\.\d{1,2}\.\d{4}")


def ist_tabelle(text_layout):
    return any(RE_T_ERKENNUNG.match(z) for z in text_layout.split("\n"))


def parse_tabelle(text):
    """Nachbau von ParseBSITabelle (modParserBSI) für die -raw-Ausgabe."""
    r = {"ware": 0.0, "pfand": 0.0, "mwst": 0.0, "satz": None, "zeilenfehler": [], "warnungen": [], "pfandzeilen": [],
         "nachlaesse": [], "zeilen": [], "brutto": False, "rueckgaben": []}
    z = [l.strip() for l in text.replace("\r", "").replace("\f", "\n").split("\n")]
    z = [l for l in z if len(l) > 1 or l.isdigit()]   # leer und Wasserzeichen ("T", "*"), Ziffern bleiben
    kopf = next(i for i, l in enumerate(z) if RE_T_ERKENNUNG.match(l))
    # Kopf und Empfänger
    links = []
    for l in z[:kopf]:
        m = re.search(r"(\d+)\s+(\d{5,})\s+(\d{1,2}\.\d{1,2}\.\d{4})\s*$", l)
        if m:
            r["kunde"], r["renr"], r["datum"] = m.groups()
            continue
        if l.replace(" ", "") == "RECHNUNG" or "Kunden-Nr." in l:
            continue
        m = RE_T_GLN.match(l)
        if m:
            r["kgln"] = m[1].replace(" ", "")
            if links and links[-1].endswith(" RE-"):
                links[-1] = links[-1][:-4].rstrip()
            continue
        links.append(l)
    r["empfaenger"] = links
    # Kopfzeile der Tabelle endet mit "zzgl. MwSt."
    i = kopf
    while i < len(z) and "MwSt" not in z[i]:
        i += 1
    i += 1
    # Sammler wie in VBA: 0 nichts, 1 Lieferschein, 2 Lieferort, 3 Position
    pos_erwartet, modus, sammler, puf = 1, "pos", 0, []
    ls, lieferort = [], None

    def ist_posstart(k):
        m = RE_T_POSSTART.match(z[k])
        if not m or int(m[1]) != pos_erwartet:
            return None
        if m[3] is None and k + 1 < len(z) and re.match(r"^\d", z[k + 1]):
            return None                        # Mengenzeile ("25 500"), keine neue Position
        return m

    def abschliessen():
        nonlocal sammler, puf, lieferort
        if sammler == 1:
            ls.append(puf)
        elif sammler == 2:
            lieferort = puf
        elif sammler == 3:
            position(puf[0], puf[1], " ".join(puf[2:]).strip())
        sammler, puf = 0, []

    def position(pos, art, rest):
        m = RE_T_LEERGUT.match(rest)
        if m:
            r["rueckgaben"].append((art, m[1], zahl(m[2])))
            return
        m = RE_T_WARE.match(rest)
        if not m:
            r.setdefault("nicht", []).append(f"{pos} {art} {rest}")
            return
        menge, preis, betrag = zahl(m[2]), zahl(m[5]), zahl(m[6])
        if betrag < 0 < menge:
            menge = -menge
        if abs(round(menge * preis, 2) - betrag) > 0.005:
            r["zeilenfehler"].append(f"{pos} {art} {rest}")
        r["ware"] += betrag
        r["zeilen"].append(("Ware", menge, preis, betrag))

    while i < len(z):
        l = z[i]
        if modus == "pos":
            m = ist_posstart(i)
            if m:
                abschliessen()
                sammler, puf = 3, [m[1], m[2]] + ([m[3]] if m[3] else [])
                pos_erwartet += 1
                i += 1
                continue
            if re.match(r"^\d+$", l) and i + 1 < len(z) and z[i + 1].startswith("geliefert am"):
                abschliessen()
                sammler, puf = 1, [l]
                i += 1
                continue
            if l.startswith("Wir lieferten an:"):
                abschliessen()
                sammler, puf = 2, [l[len("Wir lieferten an:"):].strip()]
                i += 1
                continue
            if RE_T_WW.match(l):
                abschliessen()
                modus = "summen"
            elif sammler:
                puf.append(l)
                i += 1
                continue
        m = RE_T_WW.match(l)
        if m:
            r["pdf_warenwert"] = zahl(m[1])
        elif (m := RE_T_PFAND.match(l)):
            r["pdf_pfand"] = zahl(m[1])
        elif (m := RE_T_STEUER.match(l)):
            r["satz"] = zahl(m[1])
            r["mwst"] += zahl(m[2])
        elif (m := RE_T_RB.match(l)):
            r["pdf_brutto"] = zahl(m[1])
        elif RE_T_RUNDUNG.match(l) or l.startswith("Betrag zzgl"):
            pass
        else:
            r.setdefault("nicht", []).append(l)
        i += 1
    abschliessen()
    # Lieferschein: "150425 geliefert am Nr: 25.11.2026 5392"
    r["lieferscheine"] = []
    for block in ls:
        t = " ".join(block)
        d = RE_T_DATUM.search(t)
        nummern = [x for x in t.split() if x.isdigit()]
        if d and len(nummern) >= 2:
            r["lieferscheine"].append((nummern[-1], d[0]))
    if lieferort:
        m = RE_T_LIEFERORT.match(" ".join(lieferort))
        r["lieferort"] = m.groups() if m else " ".join(lieferort)
    # Pfand als Saldo (das Layout hat kein Leergut-Konto)
    pf = r.get("pdf_pfand", 0.0)
    if pf:
        menge = 1.0 if pf > 0 else -1.0
        r["pfand"] = pf
        r["pfandzeilen"].append(("Saldo", menge, abs(pf)))
        r["zeilen"].append(("Pfand", menge, abs(pf), pf))
    if "pdf_warenwert" in r:
        r["pdf_netto"] = round(r["pdf_warenwert"] + r.get("pdf_pfand", 0.0), 2)
    return r


def pruefe_tabelle(pfad_layout):
    """Layout-Ausgabe erkennen, dann die -raw-Ausgabe gleichen Namens lesen."""
    name = os.path.basename(pfad_layout).replace("_windows", "")
    pfad_raw = os.path.join(os.path.dirname(__file__), "pdftotext_raw", name)
    r = parse_tabelle(open(pfad_raw, encoding="utf-8").read())
    netto = round(r["ware"] + r["pfand"], 2)
    mwst = round(netto * r["satz"] / 100 + 1e-9, 2) if r["satz"] is not None else None
    checks = [
        ("Warenwert", r["ware"], r.get("pdf_warenwert")),
        ("Pfand", r["pfand"], r.get("pdf_pfand")),
        ("Netto", netto, r.get("pdf_netto")),
        ("MwSt", mwst or 0.0, r["mwst"]),
        ("Brutto", netto + (mwst or 0), r.get("pdf_brutto")),
    ]
    fehler = [f"{n}: berechnet {a:.2f}, PDF {b}" for n, a, b in checks if b is None or abs(a - b) > 0.005]
    fehler += [f"Zeile Menge x Preis: {x}" for x in r["zeilenfehler"]]
    if name == "Rechnung_2604269.txt":
        erwartet = {
            "kopf": ("11737", "2604269", "25.11.2026"),
            "empfaenger": ["REWE MARKT GmbH Zweig NL. Süd", "Raiffeisenstraße 5 - 9", "61191 Rosbach v.d.H."],
            "kgln": "4388096000002",
            "lieferscheine": [("5392", "25.11.2026")],
            "lieferort": ("REWE Dominic Mayer oHG", "46653518", "4388096535184", "Oberes Tor 7", None, "91320",
                          "Ebermannstadt"),
            "positionen": 3,
            "rueckgaben": [("99001", "Euro 0,5", 25.0), ("99030", "Palette", 1.0)],
        }
        ist = {
            "kopf": (r.get("kunde"), r.get("renr"), r.get("datum")),
            "empfaenger": r["empfaenger"], "kgln": r.get("kgln"), "lieferscheine": r["lieferscheine"],
            "lieferort": r.get("lieferort"), "positionen": len([x for x in r["zeilen"] if x[0] == "Ware"]),
            "rueckgaben": r["rueckgaben"],
        }
        fehler += [f"{k}: erwartet {erwartet[k]!r}, gelesen {ist[k]!r}" for k in erwartet if erwartet[k] != ist[k]]
    print(("OK    " if not fehler else "FEHLER") + "  " + os.path.basename(pfad_layout) + "  (Tabellen-Layout, -raw)")
    for typ, menge, preis, betrag in r["zeilen"]:
        print(f"        {typ:5} {menge:+g} x {preis:.3f} = {betrag:.2f}")
    for x in r.get("nicht", []):
        print("        nicht übernommen: " + x)
    for f in fehler:
        print("        " + f)
    return not fehler


def pruefe(pfad):
    text = open(pfad, encoding="utf-8").read()
    if ist_tabelle(text):
        return pruefe_tabelle(pfad)
    if ist_flaschen_liter(text):
        roh = os.path.join(os.path.dirname(__file__), "pdftotext_raw", os.path.basename(pfad))
        if not os.path.exists(roh):     # Windows-Layout ohne Windows-raw: Poppler-raw
            roh = roh.replace("_windows", "")
        r = parse(open(roh, encoding="utf-8").read(), fl=True)
    else:
        r = parse(text)
    if r["brutto"]:
        return pruefe_brutto(pfad, r)
    if not r["zeilen"] and r.get("pdf_brutto") == 0.0 and not r["warnungen"]:
        # wie modPruefen.BelegOhneBetrag: keine berechnete Position, 0,00 -> keine E-Rechnung
        print("OK      " + os.path.basename(pfad) + "  (Beleg ohne Betrag, keine E-Rechnung nötig)")
        return True
    if ist_flaschen_liter(text) and r["satz"] is None and not r.get("ig"):
        # VBA SteuernAbschliessen: keine MwSt, Empfänger in anderem EU-Land mit USt-IdNr. (RE 2615039)
        ustid, _, land = ausland_raw(open(roh, encoding="utf-8").read())
        if land not in ("DE", "CH") and ustid:
            r["ig"], r["ustid"] = True, ustid
    netto = round(r["ware"] + r["pfand"], 2)
    if r.get("ig"):
        mwst = 0.0                       # innergemeinschaftliche Lieferung, Kategorie K
    elif r["satz"] is None:
        mwst = None
    else:
        mwst = round(netto * r["satz"] / 100 + 1e-9, 2)
    checks = [
        ("Warenwert", r["ware"], r.get("pdf_warenwert")),
        ("Pfand", r["pfand"], r.get("pdf_pfand")),
        ("Netto", netto, r.get("pdf_netto")),
        ("MwSt", mwst or 0.0, r["mwst"]),
        ("Brutto", netto + (mwst or 0), r.get("pdf_brutto")),
    ]
    if mwst is None:
        checks.append(("MwSt-Satz", 0, None))
    if r.get("ig") and not r.get("ustid"):
        checks.append(("USt-IdNr. bei innergemeinschaftlicher Lieferung", 0, None))
    fehler = [f"{n}: berechnet {a:.2f}, PDF {b}" for n, a, b in checks if b is None or abs(a - b) > 0.005]
    fehler += [f"Zeile Menge x Preis: {z}" for z in r["zeilenfehler"]]
    fehler += r["warnungen"]
    if "sepa_betrag" in r and abs(r["sepa_betrag"] - (r.get("pdf_brutto") or 0)) > 0.005:
        fehler.append(f"SEPA-Betrag {r['sepa_betrag']} <> Rechnungsbetrag")
    print(("OK    " if not fehler else "FEHLER") + "  " + os.path.basename(pfad))
    for art, mg, satz in r["pfandzeilen"]:
        print(f"        Pfand {art}: {mg:+g} x {satz:.2f}")
    for art, basis, proz, betrag in r["nachlaesse"]:
        print(f"        Nachlass {art} {proz:.2f} % auf {basis:.2f}: -{betrag:.2f}")
    if r.get("ig"):
        print(f"        Innergemeinschaftliche Lieferung (K, 0 %), USt-IdNr. {r.get('ustid')}")
    for z in open(pfad, encoding="utf-8").read().split("\n"):
        m = RE_FILIALE.search(z)
        if m:
            print(f"        Lieferfiliale: PLZ {m[1]}, Ort {m[2]}, Straße {m[3]}")
    if os.path.basename(pfad) == "Rechnung_2604302.txt" and not any(
            (m := RE_FILIALE.search(z)) and m.groups() == ("95233", "Helmbrechts", "Frankenstr. 13")
            for z in open(pfad, encoding="utf-8").read().split("\n")):
        fehler.append("Lieferfiliale nicht erkannt")
    if "sepa" in r:
        print("        SEPA-Lastschrift: Mandat %s, Gläubiger-ID %s, Einzug %s" % r["sepa"])
    for f in fehler:
        print("        " + f)
    return not fehler


def pruefe_brutto(pfad, r):
    """Rechnung mit Bruttobeträgen: Abgleich wie modPruefen mit Toleranz 1 Cent je Position."""
    netto, summe, mwst, rundung = brutto_in_netto(r)
    tol = 0.01 * len(netto) + 1e-9
    wareB = sum(kfm(z[3] * (1 + r["satz"] / 100)) for z in netto if z[0] != "Pfand")
    pfandB = sum(kfm(z[3] * (1 + r["satz"] / 100)) for z in netto if z[0] == "Pfand")
    checks = [
        ("Warenwert brutto", wareB, r.get("pdf_warenwert"), tol),
        ("Pfand brutto", pfandB, r.get("pdf_pfand"), tol),
        ("Netto", summe, None if r.get("pdf_brutto") is None else r["pdf_brutto"] - r["mwst"], 0.005),
        ("MwSt", mwst, r["mwst"], 0.005),
        ("Zahlbetrag", summe + mwst + rundung, r.get("pdf_brutto"), 0.005),
        ("Rundung", abs(rundung), 0.0, 0.005),
    ]
    fehler = [f"{n}: berechnet {a:.2f}, PDF {b}" for n, a, b, t in checks if b is None or abs(a - b) > t]
    fehler += [f"Zeile Menge x Preis: {z}" for z in r["zeilenfehler"]]
    fehler += [f"Menge x Nettopreis <> Betrag: {z}" for z in netto if abs(kfm(z[1] * z[2]) - z[3]) > 0.005]
    fehler += r["warnungen"]
    print(("OK    " if not fehler else "FEHLER") + "  " + os.path.basename(pfad))
    print(f"        Bruttobeträge ({r['satz']:.0f} %): netto {summe:.2f}, MwSt {mwst:.2f}, Rundungsbetrag (BT-114) {rundung:+.2f}")
    for typ, menge, preis, betrag in netto:
        print(f"        {typ:5} {menge:+g} x {preis:.4f} = {betrag:.2f}")
    for f in fehler:
        print("        " + f)
    return not fehler


def test_differenz_null():
    """Lieferung = Rückgabe (Differenz 0, kein Pfandbetrag im PDF) muss zwei Positionen ergeben.

    Grundlage ist das echte Muster 2603587 (Windows). Die Zeile "Kasten leer" ohne
    Bewegung wird spaltengenau zu 5 geliefert / 5 zurück umgeschrieben.
    """
    pfad = os.path.join(os.path.dirname(__file__), "pdftotext", "Rechnung_2603587_windows.txt")
    text = open(pfad, encoding="utf-8").read()
    alt = next(z for z in text.split("\n") if z.startswith("99009 Kasten leer"))
    neu = alt[:38] + "5".ljust(10) + "5" + alt[49:]
    assert alt[38:49].strip() == "", "Spalten LIEFERUNG/ZURÜCK in der Musterzeile nicht leer"
    r = parse(text.replace(alt, neu))
    zeilen = [z for z in r["pfandzeilen"] if z[0] == "99009"]
    ok = zeilen == [("99009", 5.0, 1.5), ("99009", -5.0, 1.5)] and not r["warnungen"]
    print(("OK    " if ok else "FEHLER") + "  Differenz 0 (synthetisch aus 2603587): " + repr(zeilen))
    return ok


def test_tabelle_grenzfaelle():
    """Bezeichnung endet auf eine Zahl ("P 5"), Leergutmenge sieht aus wie ein Positionsbeginn ("6 120")."""
    pfad = os.path.join(os.path.dirname(__file__), "pdftotext_raw", "Rechnung_2604269.txt")
    text = open(pfad, encoding="utf-8").read()
    text = text.replace("Pilsner 0,5 /\nP11", "Bernstein Radler 0,5 /\nP 5").replace("\n25 500\n", "\n6 120\n")
    r = parse_tabelle(text)
    ok = (len(r["zeilen"]) == 4 and abs(r["ware"] - 283.5) < 0.005 and not r["zeilenfehler"]
          and r["rueckgaben"] == [("99001", "Euro 0,5", 6.0), ("99030", "Palette", 1.0)])
    print(("OK    " if ok else "FEHLER") + "  Tabellen-Layout Grenzfälle (synthetisch aus 2604269): " + repr(r["rueckgaben"]))
    return ok


def test_kopf():
    """Kundennummer, Rechnungsnummer und Datum in jeder Musterdatei (RE 2604142: Datum "8.11.2026")."""
    ok = True
    for pfad in sorted(glob.glob(os.path.join(os.path.dirname(__file__), "pdftotext*", "*.txt"))):
        nr = re.search(r"Rechnung_(\d+)", os.path.basename(pfad))[1]
        treffer = [m for z in open(pfad, encoding="utf-8").read().split("\n") if (m := RE_KOPF.search(z))]
        if not treffer or treffer[0][2] != nr:
            print(f"FEHLER  Kopf nicht erkannt: {os.path.basename(pfad)}")
            ok = False
    print(("OK    " if ok else "FEHLER") + "  Kopf (Kundennummer, Rechnungsnummer, Datum) in allen Mustern")
    return ok


RE_PLZ = re.compile(r"^(?:([A-Z]{1,3})\s*-\s*(\d{4,5})|(\d{5}))\s+(.+)$")
# vierstellige alte PLZ nur in der letzten Anschriftszeile (EmpfaengerSetzen, ab 1.64.19, RE 2627539)
RE_PLZ4 = re.compile(r"^()(\d{4})()\s+([^\d\s].*)$")


def plz_zeile(links):
    """Nachbau EmpfaengerSetzen: Index der Zeile "PLZ Ort", sonst vierstellige PLZ in der letzten Zeile."""
    k = next((i for i, z in enumerate(links) if RE_PLZ.match(z)), None)
    if k is None and len(links) >= 3 and RE_PLZ4.match(links[-1]):
        k = len(links) - 1
    return k
RE_TELEFON = re.compile(r"^(?:Tel\.?:?\s*)?\+?\d[\d \-/()]{5,}\d$")
RE_REGLN = re.compile(r"^RE-GLN:\s*([\d ]+)$")
RE_OT = re.compile(r"^(OT|Ortsteil)\s+\S")
RE_MITGL = re.compile(r"^[Mm]itgl(?:ieds)?\.?\s*-?\s*[Nn]r\.?\s*:?\s*(\d[\d ]*\d)$")
RE_KOPF_ILN = re.compile(r"^ILN:\s*(\d{13})?$")
ANREDEN = {"herr", "herrn", "herren", "frau", "firma", "familie"}


def spalten(s):
    return [x.strip() for x in re.split(r"\s{3,}", s.strip()) if x.strip()]


def empfaenger_raw(raw):
    """Layout Flaschen/Liter: Anschrift aus dem -raw-Text (Nachbau ParseBSI mit rumpf)."""
    links = []
    for z in raw.split("\f")[0].split("\n"):
        s = z.strip()
        if "(Bei Zahlung" in s or "ARTNR" in s:
            break
        s = s.replace("R E C H N U N G", "").replace("LIEFERSCHEIN/RECHNUNG", "").strip()
        if re.match(r"^Lieferanten.*Nr.*\d$", s):
            continue                        # VBA: Protokoll Info, nicht in die Anschrift
        if s and not (not links and s.lower() in ANREDEN):
            links.append(s)
    k = plz_zeile(links)
    if k is None or k < 2:
        return None
    # USt-IdNr. als eigene Namenszeile ("P.IVA IT00404990681") gehört nicht in den Namen
    name = [z for j, z in enumerate(links[:k - 1]) if j == 0 or not RE_VAT_ZEILE.match(z)]
    return " ".join(name), "", links[k - 1]


RE_VAT_ZEILE = re.compile(r"^(?:P\.?\s*IVA|USt-?\s*Id(?:\.?\s*-?\s*Nr)?\.?|VAT(?:\s*(?:Reg\.?\s*)?No\.?)?|TVA|BTW|NIF|CIF)\s*:?\s*([A-Z]{2}[\w .-]*\w)$", re.I)
RE_LAND_NAME = re.compile(r"^(.+?)\s*[-,]\s*([^\s\d,()-]+)$")
LAENDER = {"italy": "IT", "italien": "IT", "italia": "IT", "austria": "AT", "österreich": "AT", "france": "FR",
           "frankreich": "FR", "schweiz": "CH", "switzerland": "CH", "deutschland": "DE"}   # Auszug aus LandAusName


def ausland_raw(raw):
    """Nachbau EmpfaengerSetzen: USt-IdNr. aus der Namenszeile, Land aus dem Ort."""
    links = [z.strip().replace("R E C H N U N G", "").strip() for z in raw.split("\f")[0].split("\n")]
    links = [z for z in links[:links.index(next(z for z in links if "(Bei Zahlung" in z))] if z]
    k = next(i for i, z in enumerate(links) if RE_PLZ.match(z))
    ustid = next((re.sub(r"[ .\-/]", "", m[1]).upper() for z in links[1:k - 1] if (m := RE_VAT_ZEILE.match(z))), None)
    ort, land = RE_PLZ.match(links[k])[4], "DE"
    m = RE_LAND_NAME.match(ort)
    if m and m[2].lower() in LAENDER:
        ort, land = m[1], LAENDER[m[2].lower()]
    return ustid, ort, land


def kopf_fl(text):
    """Nachbau von Kopf-ILN und LieferungAnLesen (Layout Flaschen/Liter, -layout-Text)."""
    r = {"kgln": None, "lname": None, "lstrasse": None, "marktnr": None, "lplz": None, "lort": None, "lgln": None}
    zeilen = text.split("\f")[0].split("\n")
    for i, l in enumerate(zeilen):
        if "ARTNR" in l and "BEZEICHNUNG" in l:
            break
        s = l.lstrip()
        if "Lieferung an:" in l:
            von = l.index("Lieferung an:") + 13
            c = spalten(l[von:])
            r["lname"], r["lstrasse"] = (c + [None, None])[:2]
            name_pos = l.index(c[0], von) if c else -1
            str_pos = l.index(c[1], name_pos + len(c[0])) if len(c) > 1 else -1
            name = [c[0]] if c else []
            # mehrzeiliger Name (RE 2600014): Zeile darüber allein in der Namensspalte
            for z in reversed(zeilen[max(i - 4, 0):i]):
                if not z.strip():
                    continue
                if name_pos < 0 or abs(len(z) - len(z.lstrip()) - name_pos) > 2 or len(spalten(z)) != 1:
                    break
                name.insert(0, z.strip())
            for z in zeilen[i + 1:]:
                if "ARTNR" in z and "BEZEICHNUNG" in z:
                    break
                von = 0
                for x in spalten(z):
                    pos = z.index(x, von)
                    von = pos + len(x)
                    if (m := re.match(r"^Markt(?:nummer)?:\s*(\d+)$", x)):
                        r["marktnr"] = m[1]
                    elif (m := re.match(r"^(?:ILN|GLN)\.?:\s*(\d{13})$", x)):
                        r["lgln"] = m[1]
                    elif re.match(r"^(?:ILN|GLN)\.?:\s*\d*$", x):
                        pass                # "ILN:" ohne Nummer
                    elif (m := RE_PLZ.match(x)):
                        r["lplz"], r["lort"] = (m[2] or m[3]), m[4].strip()
                    elif str_pos >= 0 and pos < str_pos - 5:
                        name.append(x)      # linke Spalte: Fortsetzung des Namens
                    elif not r["lort"]:
                        r["lort"] = x
            if name:
                r["lname"] = " ".join(name)
            break
        if s and len(l) - len(s) < 30:
            if "     " in s:
                s = s[:s.index("     ")]
            m = RE_KOPF_ILN.match(s.strip())
            if m and m[1]:
                r["kgln"] = m[1]
    return r


def empfaenger(text):
    """Nachbau von Kopf/Anschrift (Layout STANDARD) und EmpfaengerSetzen: Name, Zusatz, Straße."""
    links = []
    for l in text.split("\f")[0].split("\n"):
        if "Wir lieferten an:" in l or "Lieferung an:" in l or ("ARTNR" in l and "BEZEICHNUNG" in l):
            break
        s = l.lstrip()
        if s and len(l) - len(s) < 30:
            if "     " in s:
                s = s[:s.index("     ")]
            s = s.strip()
            if RE_REGLN.match(s) or RE_KOPF_ILN.match(s) or RE_TELEFON.match(s) or s.lower().startswith("per "):
                continue
            if not links and s.lower() in ANREDEN:
                continue
            links.append(s)
    k = plz_zeile(links)
    if k is None or k < 2:
        return None
    name, zusatz, zr = [], [], ""
    for j, z in enumerate(links[:k - 1]):
        if j > 0 and RE_MITGL.match(z):
            zr = RE_MITGL.match(z)[1].replace(" ", "")      # Mitgliedsnummer -> ZR-Nummer, nicht in den Namen
            continue
        (zusatz if j > 0 and RE_OT.match(z) else name).append(z)
    empfaenger.zr = zr
    return " ".join(name), ", ".join(zusatz), links[k - 1]


def test_empfaenger():
    """Ortsteil (OT ...) ist Adresszusatz, nicht Teil des Namens (Getränke Hoffmann, RE 2604302)."""
    ok = True
    erwartet = {"Rechnung_2604302.txt": ("Getränke Hoffmann Gruppe KG", "OT Groß Kienitz", "Am Weidendamm 1"),
                "Rechnung_2604142.txt": ("Getränke Hoffmann Gruppe KG", "OT Groß Kienitz", "Am Weidendamm 1"),
                "Rechnung_2603894.txt": ("Markgrafen Getränkevertrieb GmbH", "", "Lichtenfelser Str. 6"),
                "Rechnung_2604304.txt": ("SAGASSER Fachmarkt West GmbH & Co. KG", "", "Gärtnersleite 5"),
                "Rechnung_2604311.txt": ("Getränke Ziegler GmbH", "", "Bräunleinsberg 2")}
    zr_soll = {"Rechnung_2604311.txt": "2700040", "Rechnung_2604747.txt": "2700420"}
    for pfad in sorted(glob.glob(os.path.join(os.path.dirname(__file__), "pdftotext", "*.txt"))):
        name = os.path.basename(pfad).replace("_windows", "")
        r = empfaenger(open(pfad, encoding="utf-8").read())
        if r and getattr(empfaenger, "zr", "") != zr_soll.get(name, ""):
            print(f"FEHLER  ZR-Nummer {os.path.basename(pfad)}: {getattr(empfaenger, 'zr', '')!r}")
            ok = False
        if name in erwartet and r != erwartet[name]:
            print(f"FEHLER  Empfänger {os.path.basename(pfad)}: {r!r}")
            ok = False
        elif r and r[1] and name not in erwartet:
            print(f"FEHLER  unerwarteter Adresszusatz in {os.path.basename(pfad)}: {r!r}")
            ok = False
    print(("OK    " if ok else "FEHLER") + "  Empfänger: Ortsteil als Adresszusatz (2604302, 2604142), Mitgl. Nr. als ZR-Nummer (2604311), übrige Namen unverändert")
    return ok


def test_flaschen_liter():
    """Layout Flaschen/Liter (Brauerei mit "Liefertag: ... Nr:"): Kopf und Lieferort aus -layout
    (Windows und Linux), Positionen aus -raw. Erwartet: Lieferschein, Anzahl Positionen,
    Warenwert nach Vergütung/Skonto/CO2, Folgezeilen, Nicht übernommenes, Empfänger, Kopf."""
    pfad = os.path.dirname(__file__)
    markgrafen = ("Markgrafen-Getränke-Vertrieb GmbH", "", "Lichtenfelser Straße 6")
    leer = {"kgln": None, "lname": None, "lstrasse": None, "marktnr": None, "lplz": None, "lort": None, "lgln": None}
    soll = {
        "2625576": ([("27630", "3.12.2026")], 2, 58.81, None, ["Kunde zahlt sofort"], None, leer),
        "2625469": ([("27394", "1.12.2026")], 11, 718.98, ["5 Flaschen mit Glas", "5 Flaschen mit Glas", "Preisausgleich"],
                    ["Es gelten die Konditionen aus der Konditionsvereinbarung.",
                     "Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"], markgrafen,
                    dict(leer, lname="Markgrafen Getränkemarkt", lstrasse="Könitzerstraße 1b", marktnr="300",
                         lort="Kaulsdorf", lgln="4014418073002")),
        "2625393": ([("25837", "11.11.2026")], 4, 207.10, None, None,
                    ("Alexander Fritz Gaststätte Linkenmühle", "", "Linkenmühle 92"), leer),
        "2625340": ([("27334", "30.11.2026")], 8, -21.00, None, ["Korrektur zum LS 20925", "Gutschrift Aktion KW 38"],
                    ("EDEKA Handelsgesellschaft Hessenring mbH", "", "Postfach 1165"),
                    dict(leer, kgln="4313865000006", lname="EDEKA Lienert e.K.", lstrasse="Straße des Friedens 22a",
                         lort="Neudietendorf", lgln="4313865042754")),
        "2625058": ([("26962", "25.11.2026")], 8, 332.50, None,
                    ["Es gelten die Konditionen aus der Konditionsvereinbarung.",
                     "Rechnung wird nach 28 Tagen auch ohne Mahnung fällig"],
                    ("EHG Nordbayern- Sachsen/Thüringen mbH Abt. Warenrechnungen", "", "Streckenfaktura"),
                    dict(leer, kgln="4314318000000", lname="EDEKA Marcel Schuldes e.K.", lstrasse="Poststraße 1",
                         lort="Bad Lobenstein", lgln="4314318076814")),
        "2623955": ([("25716", "10.11.2026")], 6, 329.85, ["Aktion BV KW46"],
                    ["Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"],
                    ("RHEIKA DELTA Warenhandelsgesellsch.mbH Ind.gebiet Pfieffeweise", "", "Postfach 1335"),
                    dict(leer, kgln="4313852000002", lname="Herkules E-Center", lstrasse="Stadtilmer Str. 101",
                         lort="Arnstadt", lgln="4313852052421")),
        # Saalfeld 30.12.2026: vierstellige alte PLZ "3502 Melsungen" im BSI-Kundenstamm (Kunde 32131)
        "2627539": ([("29612", "29.12.2026")], 11, 531.30, None, ["Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"],
                    ("RHEIKA DELTA Warenhandelsgesellsch.mbH Ind.gebiet Pieffewiese", "", "Postfach 1335"),
                    dict(leer, kgln="4313852000002", lname="Herkules E-Center", lstrasse="Harjesstraße 4",
                         lort="Gotha", lgln="4313852047731")),
        "2623455": ([("25255", "4.11.2026")], 19, -1220.52, None, None,
                    ("Falko Tiesel Fahrgastschifffahrt GmbH", "", "An der Sperrmauer 1"), leer),
        "2623257": ([("24964", "2.11.2026")], 20, 1957.11, ["Korr.MDE 010"],
                    ["Lastschrifteinzug", "Fällt der Termin auf ein Wochenende/Feiertag, wird am nächstmöglichen Termin eingezogen."],
                    ("Sagasser Fachmarkt Ost GmbH & Co. KG", "", "Gärtnersleite 5"),
                    dict(leer, lname="SAGASSER-Getränkefachmarkt", lstrasse="Anne-Frank-Straße 1", lort="Schwarza",
                         lgln="4260701360650")),
        "2624214": ([("26024", "13.11.2026")], 7, 350.15, None, ["Rechnung wird nach 29 Tagen auch ohne Mahnung fällig"],
                    ("Netto Marken-Discount Stiftung & Co.KG", "", "Industriepark Ponholz 1"),
                    dict(leer, lname="Netto-Markendiscount", lstrasse="Finkenweg 1", marktnr="5611", lort="Gorndorf",
                         lgln="4331328056117")),
        "2624958": ([("26896", "24.11.2026")], 14, 1783.05, ["6 auf einen Streich", "Preisausgleich"],
                    ["Es gelten die Konditionen aus der Konditionsvereinbarung.",
                     "Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"], markgrafen,
                    dict(leer, lname="Markgrafen Getränkemarkt", lstrasse="Kulmbacherstraße 20", marktnr="738",
                         lort="Saalfeld", lgln="4014418077383")),
        "2622627": ([("24362", "27.10.2026")], 4, 450.68, None,
                    ["Es gelten die Konditionen aus der Konditionsvereinbarung.", "Liefertag entspricht Leistungsdatum.",
                     "Rechnung wird nach 38 Tagen auch ohne Mahnung fällig"],
                    ("Kaufland Dienstleistung GmbH & Co.KG", "", "Postfach 1155"),
                    dict(leer, kgln="4300175000000", lname="Kaufland Erfurt", lstrasse="Nordhäuser Straße 73t",
                         lort="Erfurt-Gispersleben", lgln="4300175420006")),
        "2621600": ([("23249", "13.10.2026")], 5, 501.30, None,
                    ["Wochenendbereitschaftstelefon: 0151-62914059", "Zeit von 08:00-16:00 Uhr",
                     "Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"],
                    ("EDEKA Handelsgesellschaft Hessenring mbH", "", "Postfach 1165"),
                    dict(leer, kgln="4313865000006", lname="EDEKA Lienert e.K.", lstrasse="Straße des Friedens 22a",
                         lort="Neudietendorf", lgln="4313865042754")),
        "2619917": ([("20400", "8.09.2026"), ("20399", "8.09.2026"), ("20417", "8.09.2026"), ("20419", "8.09.2026"),
                     ("20489", "9.09.2026"), ("20490", "9.09.2026"), ("20491", "9.09.2026"), ("20492", "9.09.2026"),
                     ("20493", "9.09.2026"), ("20494", "9.09.2026"), ("20621", "10.09.2026"), ("20638", "10.09.2026"),
                     ("20757", "11.09.2026"), ("20781", "11.09.2026"), ("20783", "11.09.2026"), ("20854", "14.09.2026"),
                     ("20857", "14.09.2026"), ("21574", "22.09.2026")], 125, 33497.22,
                    ["je 1 Druckminderer", "1 Zapfkopf", "1 Bierleitung", "mit Premix-Anlage", "mit innenliegender Bar", "SLF-BS 131",
                     "mit Premix-Anlage", "mit innenliegender Bar", "SLF-BS 10", "mit 2 Zapfköpfen", "1 Kegzapfkopf + 1 CO2 Leitung",
                     "2 Bierleitungen+3 Absperrhähne", "je 2 Druckminderer", "2 Zapfköpfen", "2 Bierleitungen", "je 2 Druckminderer",
                     "2 Zapfköpfen", "2 Bierleitungen", "Donnerstagabend", "Anlieferung Danilo Hendrich", "fehlende Gläser",
                     "fehlende Gläser"],
                    ["Anlieferung am Samstag", "Wochenendbereitschaftstelefon: 0151-62914059", "Zeit von 08:00-16:00 Uhr",
                     "Rechnung wird nach 14 Tagen auch ohne Mahnung fällig"],
                    ("Markus Truppel Florian Pischel Dreiklang Event GmbH", "", "Markt 25/26"), leer),
        "2621941": ([("23627", "19.10.2026")], 7, 187.22, None,
                    ["Wochenendbereitschaftstelefon: 0151-62914059", "Zeit von 08:00-16:00 Uhr",
                     "Rechnung wird nach 27 Tagen auch ohne Mahnung fällig"],
                    ("REWE Markt GmbH -Ost-", "", "Domstr. 20"),
                    dict(leer, lname="REWE André Schneider oHG", lstrasse="Rathenaustraße 5-7", lort="Saalfeld",
                         lgln="4388092593225")),
        # Saalfeld 22.12.2026: Lieferort mit dreizeiligem Namen, Ort rechts, keine PLZ (2600014);
        # Barverkauf mit Leergut-Konto ohne Saldo-Spalten (2600013); Beleg ohne Betrag (2600011)
        "2600014": ([("31", "2.01.2026")], 4, 115.42, None, ["Kunde zahlt sofort"],
                    ("Herr Klaus-Martin Stöcker", "", "Dorfstraße 6a"),
                    dict(leer, lname="Klaus-Martin Stöcker SV Orlamünde e.V./ Abt. Darts", lstrasse="Dorfstraße 4",
                         lort="Eichenberg")),
        "2600013": ([("30", "2.01.2026")], 3, -52.99, None, None, ("Marcel Stark", "", "Karl-Marx-Straße 43"), leer),
        "2600011": ([("27", "2.01.2026")], 0, 0.0, None, None, None, leer),
        "2615039": ([("14727", "28.07.2026")], 5, 5017.60, None,
                    ["Wochenendbereitschaftstelefon: 0151-62914059", "Zeit von 08:00-16:00 Uhr"],
                    ("DIFFUSION BEER S.R.L.", "", "Via per Vittorito"), leer),
    }
    ok = True
    for nr, erwartet in soll.items():
        for variante in ("", "_windows"):
            p_layout = os.path.join(pfad, "pdftotext", f"Rechnung_{nr}{variante}.txt")
            p_raw = os.path.join(pfad, "pdftotext_raw", f"Rechnung_{nr}{variante}.txt")
            if not os.path.exists(p_layout):
                continue                    # z. B. 2624214: nur Windows-Ausgaben
            if not os.path.exists(p_raw):
                p_raw = p_raw.replace("_windows", "")
            raw = open(p_raw, encoding="utf-8").read()
            r = parse(raw, fl=True)
            layout = open(p_layout, encoding="utf-8").read()
            ist = (r.get("lieferscheine"), len(r["zeilen"]) - len(r["pfandzeilen"]), r.get("pdf_warenwert"),
                   r.get("folgezeilen"), r.get("nicht"), empfaenger_raw(raw), kopf_fl(layout))
            if not ist_flaschen_liter(layout):
                print(f"FEHLER  {nr}{variante}: Layout Flaschen/Liter nicht erkannt")
                ok = False
            for name, a, b in zip(("Lieferschein", "Positionen", "Warenwert", "Folgezeilen", "Nicht übernommen",
                                   "Empfänger", "Kopf/Lieferort"), ist, erwartet):
                if a != b:
                    print(f"FEHLER  {nr}{variante} {name}: erwartet {b!r}, gelesen {a!r}")
                    ok = False
    raw = open(os.path.join(pfad, "pdftotext_raw", "Rechnung_2615039.txt"), encoding="utf-8").read()
    if ausland_raw(raw) != ("IT00404990681", "Popoli (PE)", "IT"):
        print(f"FEHLER  2615039 Ausland: gelesen {ausland_raw(raw)!r}")
        ok = False
    if ausland_raw(open(os.path.join(pfad, "pdftotext_raw", "Rechnung_2622627.txt"), encoding="utf-8").read())[2] != "DE":
        print("FEHLER  2622627: Land nicht DE")
        ok = False
    # Leergut-Konto ohne Saldo: alle Zeilen aufteilbar (Lieferung -2 = Rückware, Einzelflaschen)
    r = parse(open(os.path.join(pfad, "pdftotext_raw", "Rechnung_2600013.txt"), encoding="utf-8").read(), fl=True)
    if r["warnungen"] or sorted(r["pfandzeilen"]) != sorted([("1", -1.0, 1.5), ("6", -2.0, 1.5), ("6", -3.0, 1.5),
                                                            ("20", -40.0, 0.08), ("20", -64.0, 0.08),
                                                            ("126", -1.0, 30.0), ("126", -3.0, 30.0)]):
        print(f"FEHLER  2600013 Leergut ohne Saldo: {r['pfandzeilen']!r} {r['warnungen']!r}")
        ok = False
    # Beleg ohne berechnete Position, Rechnungsbetrag 0,00 (modPruefen.BelegOhneBetrag)
    r = parse(open(os.path.join(pfad, "pdftotext_raw", "Rechnung_2600011.txt"), encoding="utf-8").read(), fl=True)
    if r["zeilen"] or r.get("pdf_brutto") != 0.0:
        print(f"FEHLER  2600011 Beleg ohne Betrag: {r['zeilen']!r} {r.get('pdf_brutto')!r}")
        ok = False
    # Saalfeld 28.12.2026: NEUER SALDO 0 leer gedruckt (2626888, Leergut 15: 1 + 2 - 3);
    # mehrere Lieferscheine (2627322: 2, 2627336: 6, Minus-Rechnung) ohne Warnung
    r = parse(open(os.path.join(pfad, "pdftotext_raw", "Rechnung_2626888.txt"), encoding="utf-8").read(), fl=True)
    if r["warnungen"] or ("15", 2.0, 1.5) not in r["pfandzeilen"] or ("15", -3.0, 1.5) not in r["pfandzeilen"]:
        print(f"FEHLER  2626888 Leergut mit leerem neuen Saldo: {r['pfandzeilen']!r} {r['warnungen']!r}")
        ok = False
    for nr, anzahl in (("2627322", 2), ("2627336", 6)):
        r = parse(open(os.path.join(pfad, "pdftotext_raw", f"Rechnung_{nr}.txt"), encoding="utf-8").read(), fl=True)
        if r["warnungen"] or len(r.get("lieferscheine", [])) != anzahl:
            print(f"FEHLER  {nr} mehrere Lieferscheine: {r.get('lieferscheine')!r} {r['warnungen']!r}")
            ok = False
    print(("OK    " if ok else "FEHLER") + "  Layout Flaschen/Liter (19 Rechnungen, Windows-raw wo vorhanden): Kopf, Lieferort, Positionen, Folgezeilen")
    return ok


# Zahlungsfrist aus dem Rechnungstext (modParserBSI.ZahlungszielLesen, ab 1.26.0)
RE_FRIST_NACH = re.compile(r"nach\s+(\d{1,3})\s+Tag(?:en)?\b.*f(?:ae|ä)llig")
RE_FRIST_SOFORT = re.compile(r"^[Zz]ahlbar\s+sofort\b")
RE_BESTELL = re.compile(r"^Be\.?\s*Nr\.?\s*:\s*(\S+)$")   # Bestellnummer (Gessner, ab 1.36.0)


def entgelt_hinweis(text):
    """Wie modParserBSI.EntgeltHinweisLesen: Satz über höchstens 3 Zeilen bis zum Punkt."""
    z = [" ".join(x.split()) for x in text.replace("\r", "").split("\n")]
    for i, h in enumerate(z):
        if "es bestehen vereinbarungen" in h.lower() or "bezüglich der entgeltminderung" in h.lower():
            j = i
            while not h.endswith(".") and j < i + 2 and j < len(z) - 1:
                j += 1
                h = h + " " + z[j]
            return h.strip()
    return ""


def null_beleg(r):
    """Wie modParserBSI.NullBeleg: Summe der Positionen 0 und Rechnungsbetrag leer oder 0."""
    return bool(r["zeilen"]) and abs(sum(z[3] for z in r["zeilen"])) < 0.005 and not r.get("pdf_brutto")


RE_FRIST_ZIEL = re.compile(r"^Zahlungsziel:?\s*(?:[^\d\r\n]*?\s)?(\d{1,3})\s*Tag(?:e|en)?\b")   # Spool, TXT2E 1.5.0 / 1.35.10


def zahlungsziel(text):
    """(Tage, Zeile) oder (-1, "")."""
    for z in text.split("\n"):
        l = z.replace("\r", "").strip()
        while "  " in l:
            l = l.replace("  ", " ")
        m = RE_FRIST_NACH.search(l)
        if not m:
            m = RE_FRIST_ZIEL.search(l)
        if m:
            return int(m.group(1)), l
        if RE_FRIST_SOFORT.search(l):
            return 0, l
    return -1, ""


def test_zahlungsziel():
    """Alle Muster in tests/pdftotext: Frist laut Rechnungstext, sonst -1."""
    pfad = os.path.join(os.path.dirname(__file__), "pdftotext")
    soll = {"2621941": 27, "2625058": 28, "2624214": 29, "2622627": 38, "2621600": 14, "2619917": 14,
            "2623955": 14, "2627539": 14, "2624958": 14, "2625469": 14, "2604142": 0, "2604302": 0}
    ok = True
    for datei in sorted(glob.glob(os.path.join(pfad, "*.txt"))):
        nr = os.path.basename(datei)[9:16]
        tage, zeile = zahlungsziel(open(datei, encoding="utf-8").read())
        if tage != soll.get(nr, -1):
            print(f"FEHLER  Zahlungsfrist {os.path.basename(datei)}: erwartet {soll.get(nr, -1)}, gelesen {tage} ({zeile!r})")
            ok = False
    print(("OK    " if ok else "FEHLER") + "  Zahlungsfrist aus dem Rechnungstext (nach n Tagen fällig / Zahlbar sofort)")
    return ok


if __name__ == "__main__":
    dateien = sys.argv[1:] or sorted(glob.glob(os.path.join(os.path.dirname(__file__), "pdftotext", "*.txt")))
    ergebnisse = [pruefe(d) for d in dateien]
    if not sys.argv[1:]:
        ergebnisse.append(test_differenz_null())
        ergebnisse.append(test_tabelle_grenzfaelle())
        ergebnisse.append(test_kopf())
        ergebnisse.append(test_empfaenger())
        ergebnisse.append(test_flaschen_liter())
        ergebnisse.append(test_zahlungsziel())
    sys.exit(0 if all(ergebnisse) else 1)
