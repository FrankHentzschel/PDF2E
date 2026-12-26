import sys
# Erzeugt die Starter-Mappe Start.xlsx (Blatt "Starter"), vorbelegt für ein Produkt.
# Ab Starter 1.2.0 ist es eine Mappe für alle Produkte; das Produkt steht im Blatt.
# Aufruf: python build_starter.py <Zieldatei.xlsx> [pdf2e|xl2e|txt2e]   (benötigt openpyxl)
# Danach in Excel: Module aus src/starter importieren, als Start.xlsm speichern,
# einmalig das Makro StarterEinrichten ausführen (Schaltflächen "Jetzt starten", "Vorversion starten").
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

out = sys.argv[1]
PROD = (sys.argv[2] if len(sys.argv) > 2 else "pdf2e").upper()
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="7A4A12")
INP = PatternFill("solid", fgColor="FFF8E1")
HINW = Font(italic=True, color="777777")

wb = Workbook()
ws = wb.active
ws.title = "Starter"
ws.column_dimensions["A"].width = 34
ws.column_dimensions["B"].width = 55
ws.column_dimensions["C"].width = 80
ws["A1"] = f"Starter für {PROD}"   # Version setzt der Code (TitelSetzen)
ws["A1"].font = Font(bold=True, size=18, color="7A4A12")
ws["A2"] = ("Startet das Programm, holt neue Versionen aus dem Update-Ordner und überträgt die Werte unten in die "
            "Programmmappe. Zum Bearbeiten dieser Mappe oder für 'Vorversion starten' beim Öffnen Strg oder Umschalt gedrückt halten. "
            "Pfade absolut (C:\\..., \\\\SERVER\\...) oder relativ zum Ordner dieser Mappe (z. B. Programm, Daten\\...).")
ws["A2"].font = HINW
ws["A3"] = "Nach dem Import von modStarter.bas einmal Alt+F8 > StarterEinrichten ausführen (legt die Schaltflächen an), dann speichern."
ws["A3"].font = Font(bold=True, color="B00000")


def kopf(z, titel):
    for j, t in enumerate([titel, "Wert", "Hinweis"], 1):
        c = ws.cell(z, j, t); c.font = H; c.fill = HF


def zeilen(z0, daten):
    for i, (a, b, c) in enumerate(daten):
        ws.cell(z0 + i, 1, a)
        x = ws.cell(z0 + i, 2, b); x.fill = INP; x.number_format = "@"
        ws.cell(z0 + i, 3, c).font = HINW
        ws.cell(z0 + i, 3).alignment = Alignment(wrap_text=True)


kopf(4, "Starter-Einstellung")
zeilen(5, [
    ("Produkt", PROD, "PDF2E, XL2E oder TXT2E"),
    ("Update-Ordner", rf"\\SERVER\{PROD}\Programm",
     f"Hier liegen {PROD}.xlsm (Mastermappe) und {PROD}.version.txt (gibt die Version vor, auch eine ältere), "
     f"optional Start.xlsm + Start.version.txt für das Starter-Update. Einzelplatz: z. B. C:\\{PROD}\\Update. Leer = keine Update-Prüfung"),
    ("Programmordner lokal", rf"C:\{PROD}",
     "Lokale Kopie der Programmmappe. Im Trust Center als vertrauenswürdigen Speicherort eintragen"),
    ("Update-URL", "",
     "Kanal des Kunden auf office-dev.de (Name oder vollständige Adresse, von Frank). Der Starter holt neue Versionen "
     "zuerst von dort und legt sie im Update-Ordner für die anderen Plätze ab. Leer oder 'aus' = kein Internet-Update"),
])
# Bereich 2: Text in A10 muss genau so lauten (modStarter, BEREICH2); Liste endet an der ersten leeren Zeile
kopf(10, "Einstellung für die Programmmappe")
zeilen(11, [
    ("Backend-Pfad", rf"\\SERVER\{PROD}\Daten\{PROD}_Daten.accdb",
     "Access-Datei mit Einstellungen, Stammdaten und Verarbeitungsprotokoll; wird beim ersten Start angelegt. Leer = ohne Backend"),
] + ([("pdftotext-Pfad", r"C:\Tools\xpdf\pdftotext.exe", "Pfad zu pdftotext.exe auf diesem Platz (leer = Wert aus den Einstellungen)")] if PROD == "PDF2E" else []))
ws["A14"] = ("Diese Werte schreibt der Starter bei jedem Start in das Blatt 'Arbeitsplatz' der Programmmappe. "
             "Alle anderen Einstellungen (Ordner, Sicherung, Mailvorlage ...) pflegst du in der Programmmappe; sie liegen im Backend "
             "und gelten für alle Plätze; abweichende Werte für einzelne Plätze dort über die Spalte 'Arbeitsplatz'.")
ws["A14"].font = HINW
ws.freeze_panes = "A4"
wb.save(out)
