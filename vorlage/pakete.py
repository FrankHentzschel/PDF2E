"""Erzeugt die Auslieferungs-ZIPs für PDF2E, XL2E und TXT2E.

Aufruf:  python vorlage/pakete.py <Zielordner> [<Logo-Ordner>]   (Standard: /mnt/project-files/, ohne Logos Abbruch)

Je Produkt entsteht <NAME>_<VERSION>.zip mit
  <NAME>.xlsx          Arbeitsmappe (vorlage/build_xlsx.py)
  src/                 alle Module aus src/<produkt> (VbaSync-Format, "Alle importieren")
  logo/                Logos aus dem Logo-Ordner (Pflicht, siehe LOGOS)
  starter/             Starter-Mappe Start.xlsx und ihre Module (src/starter)
  ANLEITUNG.md         PDF2E: ANLEITUNG.md, XL2E: ANLEITUNG_XL2E.md, TXT2E: ANLEITUNG_TXT2E.md
  Anwenderhilfe_<NAME>_<VERSION>.pdf   aus doku/anwenderhilfe.md (doku/anwenderhilfe_pdf.py),
                       zusätzlich einzeln im Zielordner
Vorher prüft tests/anwenderhilfe_test.py, ob die Anwenderhilfe zum Code passt;
schlägt die Prüfung fehl, entsteht kein Paket.
Die VBA-Dateien werden in Windows-1252 mit CRLF gepackt (wie der VBA-Editor sie braucht).
"""
import os, re, subprocess, sys, tempfile, zipfile

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PRODUKTE = {
    "pdf2e": {"name": "PDF2E", "anleitung": "ANLEITUNG.md"},
    "xl2e": {"name": "XL2E", "anleitung": "ANLEITUNG_XL2E.md"},
    "txt2e": {"name": "TXT2E", "anleitung": "ANLEITUNG_TXT2E.md"},
}
STANDARD_LOGO_ORDNER = "/mnt/project-files/"
# Logo-Dateien je Produkt (relativ zum Logo-Ordner); fehlende werden übersprungen
LOGOS = {
    "pdf2e": ["pdf2e/logo/pdf2e_logo.jpg", "pdf2e/logo/pdf2e_logo.bmp", "pdf2e/logo/pdf2e.ico",
              "pdf2e/logo/officedev_logo.jpg", "pdf2e/logo/officedev_logo.bmp"],
    "xl2e": ["pdf2e/logo/officedev_logo.jpg", "pdf2e/logo/officedev_logo.bmp",
             "xl2e/logo/fiedler_logo_hoch.png"],
    "txt2e": ["pdf2e/logo/officedev_logo.jpg", "pdf2e/logo/officedev_logo.bmp"],
}


def vba_bytes(pfad):
    """Datei als cp1252 mit CRLF, unabhängig davon, wie sie ausgecheckt ist."""
    roh = open(pfad, "rb").read()
    try:
        text = roh.decode("utf-8")
    except UnicodeDecodeError:
        text = roh.decode("cp1252")
    text = text.replace("\r\n", "\n").replace("\n", "\r\n")
    return text.encode("cp1252")


def version(prod):
    s = open(os.path.join(ROOT, "src", prod, "modProdukt.bas"), "rb").read().decode("cp1252", "replace")
    return re.search(r'TOOL_VERSION As String = "([^"]+)"', s)[1]


def paket(prod, ziel, logo_ordner):
    info = PRODUKTE[prod]
    name, ver = info["name"], version(prod)
    zip_pfad = os.path.join(ziel, f"{name}_{ver}.zip")
    with tempfile.TemporaryDirectory() as tmp:
        mappe = os.path.join(tmp, f"{name}.xlsx")
        subprocess.run([sys.executable, os.path.join(ROOT, "vorlage", "build_xlsx.py"), mappe, prod], check=True)
        hilfe = os.path.join(tmp, f"Anwenderhilfe_{name}_{ver}.pdf")
        subprocess.run([sys.executable, os.path.join(ROOT, "doku", "anwenderhilfe_pdf.py"), prod, hilfe], check=True)
        starter = os.path.join(tmp, "Start.xlsx")
        subprocess.run([sys.executable, os.path.join(ROOT, "vorlage", "build_starter.py"), starter, prod], check=True)
        with zipfile.ZipFile(zip_pfad, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(mappe, f"{name}.xlsx")
            z.write(starter, "starter/Start.xlsx")
            for f in sorted(os.listdir(os.path.join(ROOT, "src", "starter"))):
                z.writestr(f"starter/src/{f}", vba_bytes(os.path.join(ROOT, "src", "starter", f)))
            ordner = os.path.join(ROOT, "src", prod)
            for f in sorted(os.listdir(ordner)):
                if f.endswith(".frx"):
                    z.write(os.path.join(ordner, f), f"src/{f}")          # binär
                else:
                    z.writestr(f"src/{f}", vba_bytes(os.path.join(ordner, f)))
            if logo_ordner:
                for rel in LOGOS[prod]:
                    p = os.path.join(logo_ordner, rel)
                    if os.path.exists(p):
                        z.write(p, "logo/" + os.path.basename(p))
            z.write(os.path.join(ROOT, info["anleitung"]), "ANLEITUNG.md")
            z.write(hilfe, os.path.basename(hilfe))
        # Mappe zusätzlich einzeln ablegen
        os.replace(mappe, os.path.join(ziel, f"{name}.xlsx"))
        os.replace(hilfe, os.path.join(ziel, os.path.basename(hilfe)))
    print(zip_pfad)


if __name__ == "__main__":
    ziel = sys.argv[1]
    # Logo-Ordner: Argument, sonst der Projektordner (dort liegen pdf2e/logo usw.).
    # Ohne Logos entsteht kein Paket (Frank will immer komplette ZIPs).
    logos = sys.argv[2] if len(sys.argv) > 2 else STANDARD_LOGO_ORDNER
    fehlend = [p for p in PRODUKTE if not any(os.path.exists(os.path.join(logos, r)) for r in LOGOS[p])]
    if fehlend:
        sys.exit(f"Abbruch: keine Logos für {', '.join(fehlend)} im Logo-Ordner {logos} gefunden "
                 f"(Aufruf: python vorlage/pakete.py <Zielordner> <Logo-Ordner>)")
    os.makedirs(ziel, exist_ok=True)
    # Anwenderhilfe muss zum Code passen (Blätter, Spalten, Vorgaben, Einstellungen)
    subprocess.run([sys.executable, os.path.join(ROOT, "tests", "anwenderhilfe_test.py")], check=True)
    # Jede Version braucht einen Anwendertext für das Fenster „Neuerungen“ (modProdukt.Neuerungen)
    subprocess.run([sys.executable, os.path.join(ROOT, "tests", "neuerungen_test.py")], check=True)
    subprocess.run([sys.executable, os.path.join(ROOT, "tests", "spaltenbreite_test.py")], check=True)
    for p in PRODUKTE:
        paket(p, ziel, logos)
