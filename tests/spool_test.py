"""TXT2E: Spool-Datei aufteilen und Rechnungen lesen (Nachbau von modSpool und
ParseBSI mit kopfAusLayout in Python).

Prüft mit der erfundenen Musterdatei tests/spool/L400_muster (erzeugt von
tests/spool/muster_erzeugen.py):
- Aufteilen: Codepage 437, Steuerzeichen (ESC/P) entfernen, Seiten an FF trennen,
  nach Rechnungsnummer gruppieren, Duplikate und Seiten ohne Rechnungsnummer
  überspringen,
- Kopf und Anschrift aus dem Layout-Text (Kun-Nr.- und ILN-Kopf, Lieferort-Block),
- Positionen und Summen (parser_test.parse mit fl=True): Teilkästen, Pfand-Saldo
  ohne LEERGUT-KONTO, Leergutzeile mit Rest der Bezeichnung, Skonto nach
  Rückvergütung.

Echte Spool-Datei (liegt nicht im Repository, Kundendaten): Pfad in der
Umgebungsvariablen TXT2E_SPOOL, dann wird zusätzlich jede Rechnung darin auf
stimmige Summen geprüft.

Aufruf:  python tests/spool_test.py
"""
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import parser_test as P   # noqa: E402

# wie modSpool: ESC mit Folgezeichen, dann übrige Steuerzeichen außer LF/FF
RE_ESC = re.compile(r"\x1b(?:[@4567EFMPg]|[xrwWlQC-][\s\S])")
RE_STEUER = re.compile(r"[\x00-\x08\x0b\x0d-\x1f\x7f]")


def bereinigen(text):
    text = RE_ESC.sub("", text)
    return RE_STEUER.sub("", text)


def aufteilen(daten):
    """Liefert (rechnungen, uebersprungen): rechnungen = [(nr, layout)], layout mit FF zwischen den Seiten."""
    text = bereinigen(daten.decode("cp437").replace("\r\n", "\n").replace("\r\f", "\f").replace("\r", "\n"))
    rechnungen, reihenfolge, ueber = {}, [], []
    for i, seite in enumerate(text.split("\f"), 1):
        if not seite.strip():
            continue
        m = next((m for z in seite.split("\n") if (m := P.RE_KOPF.search(z))), None)
        if m is None:
            ueber.append((i, "ohne Rechnungsnummer"))
            continue
        if "Duplikat" in seite:
            ueber.append((i, "Duplikat " + m[2]))
            continue
        if m[2] not in rechnungen:
            rechnungen[m[2]] = []
            reihenfolge.append(m[2])
        rechnungen[m[2]].append(seite)
    return [(nr, "\f".join(rechnungen[nr])) for nr in reihenfolge], ueber


def rumpf(layout):
    """wie modSpool.RumpfAusLayout: je Zeile Leerzeichen zusammenfassen, Leerzeilen weg."""
    return "\f".join("\n".join(" ".join(z.split()) for z in s.split("\n") if z.strip()) for s in layout.split("\f"))


RE_KOPF_ILN = re.compile(r"^ILN(?:-Nr\.)?:\s*(\d{13})?$")
RE_LIEF_GLN = re.compile(r"^ILN(?:-Nr\.)?:\s*(\d{13})?")
RE_TITEL_GS = re.compile(r"(?:^|\s)(?:GUTSCHRIFT|G U T - S C H R I F T)(?:\s|$)")   # wie reTitelGS (1.37.1)


def kopf(layout):
    """Nachbau des Kopfteils von ParseBSI (kopfAusLayout), EmpfaengerSetzen (Auszug) und LieferortBlockLesen."""
    r = {"kunde": None, "nr": None, "datum": None, "kgln": None, "name": None, "strasse": None, "plz": None,
         "ort": None, "zr": None, "lname": None, "lstrasse": None, "lplz": None, "lort": None, "lgln": None,
         "gutschrift": False}
    zeilen = layout.split("\f")[0].split("\n")
    links = []
    for i, l in enumerate(zeilen):
        r["gutschrift"] = r["gutschrift"] or bool(RE_TITEL_GS.search(l))
        m = P.RE_KOPF.search(l)
        if m and not r["nr"]:
            r["kunde"], r["nr"], r["datum"] = m[1], m[2], m[3]
        if "Wir lieferten an:" in l:
            block = []
            for z in zeilen[i + 1:]:
                if "ARTNR" in z and "BEZEICHNUNG" in z:
                    break
                s = z.strip()
                if s:
                    mg = RE_LIEF_GLN.match(s)
                    if mg:
                        r["lgln"] = mg[1]
                        break
                    s = s.split("     ")[0]
                    if re.fullmatch(r"\d{13}", s):          # GLN ohne Beschriftung (RE 2603569)
                        r["lgln"] = s
                        break
                    block.append(s)
            k = next((j for j, z in enumerate(block) if P.RE_PLZ.match(z)), None)
            if block and k is not None and k >= 1:
                r["lname"] = " ".join(block[:max(k - 1, 1)])
                r["lstrasse"] = block[k - 1] if k >= 2 else None
                mp = P.RE_PLZ.match(block[k])
                r["lplz"], r["lort"] = mp[2] or mp[3], mp[4].strip()
            elif block:
                r["lname"] = block[0]
            if not r["nr"]:                             # Kopfzeile neben dem Lieferort (RE 2603569)
                for z in zeilen[i + 1:]:
                    if "ARTNR" in z and "BEZEICHNUNG" in z:
                        break
                    m = P.RE_KOPF.search(z)
                    if m:
                        r["kunde"], r["nr"], r["datum"] = m[1], m[2], m[3]
                        break
            break
        if "ARTNR" in l and "BEZEICHNUNG" in l:
            break
        s = l.lstrip()
        if s and len(l) - len(s) < 30:
            if "     " in s:
                s = s[:s.index("     ")]
            s = s.strip()
            mk = RE_KOPF_ILN.match(s)
            if mk:
                r["kgln"] = mk[1] or r["kgln"]
            elif not links and (s.lower() in P.ANREDEN or s == "An"):
                pass
            elif re.fullmatch(r"\d{13}", s):
                r["kgln"] = r["kgln"] or s                  # GLN ohne Beschriftung (RE 2603549)
            elif re.match(r"^Rechnungsemp.*-ILN$", s) or P.RE_TELEFON.match(s) or s.lower().startswith("per "):
                pass
            else:
                links.append(s)
    links = [z for j, z in enumerate(links) if j == 0 or z.lower() != links[j - 1].lower()]   # doppelte Zeile (RE 2603569)
    k = next((j for j, z in enumerate(links) if P.RE_PLZ.match(z)), None)
    if k is not None and k >= 2:
        name = []
        for j, z in enumerate(links[:k - 1]):
            if j > 0 and P.RE_MITGL.match(z):
                r["zr"] = P.RE_MITGL.match(z)[1].replace(" ", "")
            else:
                name.append(z)
        r["name"], r["strasse"] = " ".join(name), links[k - 1]
        mp = P.RE_PLZ.match(links[k])
        r["plz"], r["ort"] = mp[2] or mp[3], mp[4].strip()
    return r


def summen_stimmen(r):
    netto = round(r["ware"] + r["pfand"], 2)
    fehler = []
    if r.get("pdf_netto") is not None and abs(netto - r["pdf_netto"]) > 0.005:
        fehler.append(f"Netto {netto} statt {r['pdf_netto']}")
    if r.get("pdf_brutto") is not None and abs(round(r.get("pdf_netto", netto) + r["mwst"], 2) - r["pdf_brutto"]) > 0.005:
        fehler.append(f"Brutto {r['pdf_netto'] + r['mwst']} statt {r['pdf_brutto']}")
    return fehler + r["zeilenfehler"] + r["warnungen"]


def test_muster():
    pfad = os.path.join(os.path.dirname(os.path.abspath(__file__)), "spool", "L400_muster")
    rechnungen, ueber = aufteilen(open(pfad, "rb").read())
    ok = True

    def soll(name, ist, erwartet):
        nonlocal ok
        if ist != erwartet:
            print(f"FEHLER  Spool {name}: erwartet {erwartet!r}, gelesen {ist!r}")
            ok = False

    soll("Rechnungen", [nr for nr, _ in rechnungen], ["2690001", "2690002"])
    soll("übersprungen", ueber, [(3, "Duplikat 2690001"), (5, "ohne Rechnungsnummer")])
    soll("Seiten 2690001", rechnungen[0][1].count("\f") + 1, 2)
    if not ok:
        return False
    lay1, lay2 = rechnungen[0][1], rechnungen[1][1]
    soll("Layout Flaschen/Liter", (P.ist_flaschen_liter(lay1), P.ist_flaschen_liter(lay2)), (True, True))

    k1, k2 = kopf(lay1), kopf(lay2)
    soll("Kopf 2690001", (k1["kunde"], k1["nr"], k1["datum"], k1["name"], k1["strasse"], k1["plz"], k1["ort"], k1["kgln"], k1["lname"]),
         ("10001", "2690001", "26.11.2026", "Getränkemarkt Muster", "Musterweg 1", "07999", "Musterstadt", None, None))
    soll("Kopf 2690002", (k2["kunde"], k2["nr"], k2["name"], k2["strasse"], k2["plz"], k2["ort"], k2["kgln"], k2["zr"]),
         ("20002", "2690002", "Getränke Beispiel GmbH", "Postfach 12 34", "99999", "Beispielstadt", "4000000000017", "4711"))
    soll("Lieferort 2690002", (k2["lname"], k2["lstrasse"], k2["lplz"], k2["lort"], k2["lgln"]),
         ("Getränke Beispiel Filiale Nord", "Nordstraße 5", "98888", "Nordheim", "4000000000024"))

    r1, r2 = P.parse(rumpf(lay1), fl=True), P.parse(rumpf(lay2), fl=True)
    soll("Summen 2690001", summen_stimmen(r1), [])
    soll("Summen 2690002", summen_stimmen(r2), [])
    soll("Lieferschein 2690001", r1.get("lieferscheine"), [("6490", "26.11.2026")])
    soll("Teilkästen 2690001", [z[1] for z in r1["zeilen"] if z[0] == "Ware"], [3.0, 0.5, 0.5, 10.0])
    soll("Pfand-Saldo 2690001", (r1.get("pfand_saldo"), round(r1["pfand"], 2)), (True, -30.0))
    soll("Netto/MwSt/Brutto 2690001", (r1.get("pdf_netto"), r1["mwst"], r1.get("pdf_brutto")), (147.08, 27.95, 175.03))
    soll("Pfand 2690002", (sorted(r2["pfandzeilen"]), round(r2["pfand"], 2)),
         (sorted([("11", 800.0, 0.15), ("11", -740.0, 0.15), ("22", 40.0, 1.5), ("22", -37.0, 1.5),
                  ("202", 4.0, 30.0), ("202", -6.0, 30.0)]), -46.5))
    soll("Warenwert nach Nachlässen 2690002", r2.get("pdf_warenwert"), 293.76)
    # RE 2603540 (echt): "202 Fass 30,00 EU   1   37   2   39   2" - die "1" gehört zur Bezeichnung
    # RE 2603569 (Spool, Kopf "Kunden-Nr. Rechnung-Nr. Rech.Datum" neben "Wir lieferten an:", GLNs ohne Beschriftung)
    lay3 = ("\n\n         An\n         EDEKA Handelsgesellschaft Muster\n         Abteilung Streckenfaktura\n         Abteilung Streckenfaktura\n\n         97227 Rottendorf\n\n"
            "                                          R E C H N U N G\n\n"
            "       Wir lieferten an:                    Kunden-Nr.  Rechnung-Nr.  Rech.Datum\n"
            "       Diska                                   12082      2603569     24.06.2026\n\n"
            "       Lehnaustrasse 5\n       96515  Sonneberg\n       4314318274012\n"
            "    ARTNR BEZEICHNUNG                   Ka/Fa   Flaschen       Liter      PREIS   BETRAG EUR\n")
    k3 = kopf(lay3)
    soll("Kopf 2603569", (k3["kunde"], k3["nr"], k3["datum"], k3["name"], k3["strasse"], k3["plz"]),
         ("12082", "2603569", "24.06.2026", "EDEKA Handelsgesellschaft Muster", "Abteilung Streckenfaktura", "97227"))
    soll("Lieferort 2603569", (k3["lname"], k3["lstrasse"], k3["lplz"], k3["lort"], k3["lgln"]),
         ("Diska", "Lehnaustrasse 5", "96515", "Sonneberg", "4314318274012"))
    soll("Leergut mit Bezeichnungsrest", P.leergut_aufteilen("1 37 2 39", 2), (2.0, 0.0))
    # Gratisware ohne Preis (TXT2E 1.5.0, wie RE 2603539/2603542): eigene Position mit Preis 0,00,
    # "** gratis **" ohne Betrag als Vermerk an die Bezeichnung
    rg = P.parse("ARTNR BEZEICHNUNG FASS/KA FLASCHEN LITER PREIS BETRAG EUR\n"
                 "8003 Gessner Premium 30 l 9 270,000 44,11 396,99\n"
                 "8003 Gessner Premium 30 l 1 30,000\n001 ** gratis **\n"
                 "8000 Gessner Premium 20/0,5 1 20 10,000\nfür TK\n** gratis **\n", fl=True)
    soll("Gratisware", ([z for z in rg["zeilen"] if z[0] == "Ware"], rg.get("folgezeilen"), rg.get("nicht")),
         ([("Ware", 9.0, 44.11, 396.99), ("Ware", 1.0, 0.0, 0.0), ("Ware", 1.0, 0.0, 0.0)],
          ["(gratis)", "für TK", "(gratis)"], None))
    # Gessner-Antworten 07.12.2026 (TXT2E 1.6.0): Hinweis Entgeltminderung (AAK), Bestellnummer, Nullbelege
    soll("Hinweis Entgeltminderung", (
        P.entgelt_hinweis("  WARENWERT: 1,00\n   Es bestehen Vereinbarungen, aus denen sich nachträglich\n"
                          "   Minderungen des Entgelts ergeben können.\n  ****\n"),
        P.entgelt_hinweis("   Bezüglich der Entgeltminderung verweisen wir auf die\n   aktuellen Zahlungs-und Konditionsvereinbarungen.\n"),
        P.entgelt_hinweis("Zahlungsziel: 10 Tage\n")),
        ("Es bestehen Vereinbarungen, aus denen sich nachträglich Minderungen des Entgelts ergeben können.",
         "Bezüglich der Entgeltminderung verweisen wir auf die aktuellen Zahlungs-und Konditionsvereinbarungen.", ""))
    rb = P.parse("ARTNR BEZEICHNUNG Ka/Fa Flaschen Liter PREIS BETRAG EUR\nLiefertag: 23.06.2026 Nr: 3291\n"
                 "Be.Nr.: 7100384616\n3900 Gessner Bock 20/0,5 BV 40 800 400,000 10,90 436,00\n", fl=True)
    soll("Bestellnummer", (rb.get("bestellnr"), rb.get("nicht")), ("7100384616", None))
    rk = P.parse("ARTNR BEZEICHNUNG FASS/KA FLASCHEN LITER PREIS BETRAG EUR\n"
                 "6540 Gessner Festbier 30 l 1 30,000\n** gratis **\n", fl=True)
    ru = P.parse("ARTNR BEZEICHNUNG FASS/KA FLASCHEN LITER PREIS BETRAG EUR\n"
                 "6540 Gessner Festbier 30 l 1 30,000 44,11 44,11\n8003 Gessner Premium 30 l 1 30,000 44,11 44,11-\n** Rückware **\n", fl=True)
    soll("Nullbeleg (Kirmesbier, Umtausch)", (P.null_beleg(rk), P.null_beleg(ru), P.null_beleg(rb)), (True, True, False))
    # Minus-Rechnung RE 2607368 (TXT2E 1.33.5): Rückware mit Menge "5-" und positivem Betrag → Menge +5
    rm = P.parse("ARTNR BEZEICHNUNG FASS/KA FLASCHEN LITER PREIS BETRAG EUR\n"
                 "8000 Gessner Premium 20/0,5 80- 1.600- 800,000- 11,20 896,00-\n"
                 "225 Gessner Cola 20/0,5 5- 100- 50,000- 7,90 39,50\n010 ** Rückware **\n", fl=True)
    soll("Rückware in Minus-Rechnung", (rm["zeilen"], rm["zeilenfehler"]),
         ([("Ware", -80.0, 11.2, -896.0), ("Ware", 5.0, 7.9, 39.5)], []))
    # Preis mit Nachlass RE 2607448 (TXT2E 1.33.9): Betrag mit "*" am Ende, Folgezeile "15 % Preisnachlass"
    rn = P.parse("ARTNR BEZEICHNUNG Ka/Fa Flaschen Liter PREIS BETRAG EUR\n"
                 "3900 Gessner Bock 20/0,5 BV 80 1.600 800,000 8,49 679,20 *\n15 % Preisnachlass\n"
                 "3750 Gessner Doppelbock 20/0,5 BV 40 800 400,000 10,19 407,60\n", fl=True)
    soll("Position mit * (Preisnachlass)", (rn["zeilen"], rn.get("folgezeilen"), rn.get("nicht")),
         ([("Ware", 80.0, 8.49, 679.2), ("Ware", 40.0, 10.19, 407.6)], ["15 % Preisnachlass"], None))
    # Gratisrechnung RE 2604427 (TXT2E 1.26.2): WARENWERT nur mit Litersumme, ohne Betrag → Warenwert 0
    rw = P.parse("ARTNR BEZEICHNUNG Ka/Fa Flaschen Liter PREIS BETRAG EUR\n"
                 "278865 Liefertag: 31.07.2026 Nr: 4142 90000\n"
                 "6540 GESSNER Original Festb. 30 l 1 30,000\n** gratis **\nLeergutrückgabe:\n"
                 "99201 Fass 30,00 EU 1\n" + "─" * 20 + "\nWARENWERT:                       30,000\n"
                 "Zwischensumme (incl. 0,00 Pfand) 0,00\nRECHNUNGSBETRAG EUR 0,00\n", fl=True)
    soll("Gratisrechnung WARENWERT nur Liter", (rw.get("pdf_warenwert"), rw["ware"], P.null_beleg(rw)), (0.0, 0.0, True))
    soll("Zahlungsziel", (P.zahlungsziel("    Zahlungsziel: 18 Tage, 2 % Skonto\n"), P.zahlungsziel("Zahlungsziel: 10 Tage")),
         ((18, "Zahlungsziel: 18 Tage, 2 % Skonto"), (10, "Zahlungsziel: 10 Tage")))
    # Fristo RE 2607448 (TXT2E 1.35.10): Wörter vor der Tageszahl, "30Tage" ohne Leerzeichen.
    # Muster direkt aus dem VBA-Quelltext (Parser und Skonto-Angabe im Adapter)
    vba_p = open(os.path.join(os.path.dirname(__file__), "..", "src", "txt2e", "modParserBSI.bas"), encoding="cp1252").read()
    vba_a = open(os.path.join(os.path.dirname(__file__), "..", "src", "txt2e", "modAdapterSmartTools.bas"), encoding="cp1252").read()
    re_ziel = re.compile(re.search(r'Set reZiel = NeuesRegex\("(.+?)"\)', vba_p).group(1))
    re_sk = re.compile(re.search(r'Treffer\(NeuesRegex\("(Zahlungsziel.+?Skonto)"\)', vba_a).group(1))
    faelle = ["Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto", "Zahlungsziel: 30Tage, 3,5 % Skonto",
              "Zahlungsziel: 25 Tage 2 % Skonto", "Zahlungsziel: 44 Tage, 2,7 % Skonto", "Zahlungsziel: 14 Tage netto"]
    soll("Zahlungsziel mit Wort davor / ohne Leerzeichen (VBA-Muster)",
         ([int(re_ziel.search(f).group(1)) for f in faelle],
          [(m.group(1), m.group(2)) if (m := re_sk.search(f)) else None for f in faelle],
          P.zahlungsziel("Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto"),
          re_ziel.search("Zahlungsziel: nach Vereinbarung")),
         ([30, 30, 25, 44, 14],
          [("30", "3"), ("30", "3,5"), ("25", "2"), ("44", "2,7"), None],
          (30, "Zahlungsziel: Monatsrechnung 30 Tage, 3 % Skonto"), None))
    # Spool 261201 (TXT2E 1.7.1): Überschrift GUTSCHRIFT (RE 2606995), Skonto-Basis ohne Aufschlag (RE 2606989)
    kg = kopf("         An\n         Muster Verlag GmbH\n         Musterweg 1\n         99999 Musterstadt\n\n"
              "         ILN-Nr.:                                \x01   \x01 \x01 GUTSCHRIFT                    \n"
              "                                       Kunden-Nr.  Rechnung-Nr.  Rech.Datum\n"
              "         Wir lieferten an:                           35034      2606995     30.11.2026\n")
    soll("Überschrift GUTSCHRIFT", (kg["gutschrift"], kg["nr"], kg["name"], kopf("R E C H N U N G\n")["gutschrift"]),
         (True, "2606995", "Muster Verlag GmbH", False))
    rs = P.parse("ARTNR BEZEICHNUNG Ka/Fa Flaschen Liter PREIS BETRAG EUR\n"
                 "8000 Gessner Premium 20/0,5 5- 100- 50,000- 10,29 51,45-\n"
                 "6500 Gessner Orig. Festbier 20/0,5 5- 100- 50,000- 10,29 51,45-\n"
                 "Aufschlag RR Flaschenbier eigen 10-Ka 1,20 12,00-\nWARENWERT: 100,000- 114,90-\n"
                 "Skonto Ges. Vergütungssor 102,90-EU 2,00 2,06\nNETTOWERT: 112,84-\n", fl=True)
    soll("Skonto-Basis = Warenpositionen", (rs["warnungen"], rs.get("nurware")), ([], -102.9))
    print(("OK    " if ok else "FEHLER") + "  Spool-Muster: 2 Rechnungen, Duplikat und Regulierer-Kopie übersprungen, Kopf, Lieferort, Summen, Gratisware, Zahlungsziel, Hinweis, Bestellnummer, Nullbelege")
    return ok


def test_echt():
    pfad = os.environ.get("TXT2E_SPOOL")
    if not pfad:
        print("--      Echte Spool-Datei: Umgebungsvariable TXT2E_SPOOL nicht gesetzt, übersprungen")
        return True
    rechnungen, ueber = aufteilen(open(pfad, "rb").read())
    ok = True
    for nr, lay in rechnungen:
        k = kopf(lay)
        f = summen_stimmen(P.parse(rumpf(lay), fl=True))
        if not k["name"] or not k["plz"]:
            f.append("Anschrift nicht erkannt")
        if f:
            ok = False
            print(f"FEHLER  {nr}: " + "; ".join(f))
    print(("OK    " if ok else "FEHLER") + f"  Echte Spool-Datei: {len(rechnungen)} Rechnungen, {len(ueber)} Seiten übersprungen")
    return ok


if __name__ == "__main__":
    sys.exit(0 if all([test_muster(), test_echt()]) else 1)
