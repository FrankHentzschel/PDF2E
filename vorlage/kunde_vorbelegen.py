import sys, os, json, subprocess, tempfile, re
# Erzeugt eine mit Kundendaten vorbelegte Programmvorlage (<Produkt>.xlsx) für die Erstinstallation.
# Aufruf: python kunde_vorbelegen.py <pdf2e|xl2e|txt2e> <Kundendaten.json> <Ziel.xlsx>   (benötigt openpyxl)
#
# Ablauf: build_xlsx.py baut die kundenneutrale Vorlage, danach werden die Blätter Brauerei, Bankkonten,
# Zahlungskonditionen, Einstellungen und Empfaenger mit den Werten aus der JSON-Datei gefüllt. Beim ersten
# Start mit leerem Backend übernimmt das Programm diese Blätter ins neue Backend (modDaten.BackendAnlegen).
# Kundendaten (Bank, Adressen) gehören nicht ins Repo: JSON und Ergebnis liegen im Projektordner.
#
# JSON-Aufbau (alle Abschnitte optional):
#   "basis":               Text, ersetzt {BASIS} in allen Einstellungswerten (z. B. "\\\\SERVER\\TXT2E")
#   "brauerei":            {"Name": "...", "Straße": "...", ...}  Schlüssel wie Spalte A im Blatt Brauerei;
#                          unbekannte Schlüssel werden als neue Zeile angehängt (z. B. "Gläubiger-ID")
#   "bankkonten":          [[Bezeichnung, Kontoinhaber, IBAN, BIC, Standard], ...]   ersetzt alle Zeilen
#   "zahlungskonditionen": [[Bezeichnung, Text, Zieltage, Standard], ...]           ersetzt alle Zeilen
#   "einstellungen":       {"Einstellung": "Wert", ...}  nur vorhandene Einstellungen, sonst Abbruch
#   "empfaenger_datei":    Pfad zu einer Excel-Liste mit Spaltenköpfen wie Blatt Empfaenger (erstes Blatt)
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

INP = PatternFill("solid", fgColor="FFF8E1")
HIER = os.path.dirname(os.path.abspath(__file__))


def iban_ok(iban):
    s = iban.replace(" ", "").upper()
    if not re.fullmatch(r"[A-Z]{2}\d{2}[A-Z0-9]{10,30}", s):
        return False
    s = s[4:] + s[:4]
    return int("".join(str(int(c, 36)) for c in s)) % 97 == 1


def gln_ok(gln):
    if not re.fullmatch(r"\d{13}", gln):
        return False
    summe = sum(int(z) * (3 if i % 2 else 1) for i, z in enumerate(gln[:12]))
    return (10 - summe % 10) % 10 == int(gln[12])


def ustid_de_ok(ustid):
    s = ustid.replace(" ", "").upper()
    if not s.startswith("DE"):
        return True                                  # nur deutsche Nummern prüfen
    if not re.fullmatch(r"DE\d{9}", s):
        return False
    p = 10                                           # ISO 7064 MOD 11,10
    for z in s[2:10]:
        t = (int(z) + p) % 10 or 10
        p = (2 * t) % 11
    return (11 - p) % 10 == int(s[10])


def zeilen_ersetzen(ws, daten):
    for z in range(2, ws.max_row + 1):
        for s in range(1, ws.max_column + 1):
            ws.cell(z, s).value = None
    for i, row in enumerate(daten, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.fill = INP


def schluessel_zeile(ws, schluessel):
    for z in range(2, ws.max_row + 1):
        if str(ws.cell(z, 1).value or "").strip() == schluessel:
            return z
    return 0


def main():
    if len(sys.argv) != 4:
        sys.exit("Aufruf: python kunde_vorbelegen.py <pdf2e|xl2e|txt2e> <Kundendaten.json> <Ziel.xlsx>")
    prod, json_pfad, ziel = sys.argv[1].lower(), sys.argv[2], sys.argv[3]
    with open(json_pfad, encoding="utf-8") as f:
        k = json.load(f)
    warnungen = []

    subprocess.run([sys.executable, os.path.join(HIER, "build_xlsx.py"), ziel, prod], check=True)
    wb = load_workbook(ziel)

    # Brauerei
    ws = wb["Brauerei"]
    for schl, wert in k.get("brauerei", {}).items():
        z = schluessel_zeile(ws, schl)
        if z == 0:
            z = ws.max_row + 1
            ws.cell(z, 1, schl)
        c = ws.cell(z, 2, wert); c.number_format = "@"; c.fill = INP
        if len(str(wert)) > 255:
            warnungen.append(f"Brauerei '{schl}' ist länger als 255 Zeichen (Backend-Feld Text 255)")
    b = k.get("brauerei", {})
    if b.get("USt-IdNr") and not ustid_de_ok(b["USt-IdNr"]):
        warnungen.append(f"USt-IdNr {b['USt-IdNr']}: Prüfziffer falsch")
    if b.get("GLN") and not gln_ok(b["GLN"]):
        warnungen.append(f"GLN {b['GLN']}: Prüfziffer falsch")

    # Bankkonten
    if "bankkonten" in k:
        zeilen_ersetzen(wb["Bankkonten"], k["bankkonten"])
        for row in k["bankkonten"]:
            if not iban_ok(row[2]):
                warnungen.append(f"IBAN {row[2]}: Prüfziffer falsch")
        if sum(1 for row in k["bankkonten"] if str(row[4]).lower() == "x") != 1:
            warnungen.append("Bankkonten: genau ein Konto braucht Standard 'x'")

    # Zahlungskonditionen
    if "zahlungskonditionen" in k:
        zeilen_ersetzen(wb["Zahlungskonditionen"], k["zahlungskonditionen"])
        if sum(1 for row in k["zahlungskonditionen"] if str(row[3]).lower() == "x") != 1:
            warnungen.append("Zahlungskonditionen: genau eine Kondition braucht Standard 'x'")

    # Einstellungen
    ws = wb["Einstellungen"]
    basis = k.get("basis", "")
    for schl, wert in k.get("einstellungen", {}).items():
        z = schluessel_zeile(ws, schl)
        if z == 0:
            sys.exit(f"Einstellung '{schl}' gibt es in der {prod.upper()}-Vorlage nicht (Schreibweise prüfen).")
        ws.cell(z, 2).value = str(wert).replace("{BASIS}", basis)

    # Empfaenger
    n = 0
    if k.get("empfaenger_datei"):
        ws = wb["Empfaenger"]
        kopf = [str(ws.cell(1, s).value or "").strip().lower() for s in range(1, ws.max_column + 1)]
        q = load_workbook(k["empfaenger_datei"], read_only=True).worksheets[0]
        zeilen = q.iter_rows(values_only=True)
        qkopf = [str(v or "").strip().lower() for v in next(zeilen)]
        zuordnung = {i: kopf.index(h) + 1 for i, h in enumerate(qkopf) if h in kopf}
        if 1 not in zuordnung.values():
            sys.exit(f"In {k['empfaenger_datei']} fehlt die Spalte '{ws.cell(1, 1).value}'.")
        gesehen = set()
        for row in zeilen:
            werte = {zuordnung[i]: v for i, v in enumerate(row) if i in zuordnung and v not in (None, "")}
            if not werte.get(1):
                continue
            schl = str(werte[1]).strip()
            if schl in gesehen:
                warnungen.append(f"Empfänger {schl} doppelt in der Liste, nur der erste übernommen")
                continue
            gesehen.add(schl)
            n += 1
            for s, v in werte.items():
                c = ws.cell(n + 1, s, str(v).strip())
                c.number_format = "@"

    wb.save(ziel)
    print(f"{ziel}: Brauerei {len(k.get('brauerei', {}))} Werte, Bankkonten {len(k.get('bankkonten', []))}, "
          f"Einstellungen {len(k.get('einstellungen', {}))}, Empfänger {n}")
    for w in warnungen:
        print("WARNUNG:", w)


if __name__ == "__main__":
    main()
