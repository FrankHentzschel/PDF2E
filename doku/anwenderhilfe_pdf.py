"""Erzeugt die Anwenderhilfe als PDF aus doku/anwenderhilfe.md.

Aufruf:  python doku/anwenderhilfe_pdf.py <pdf2e|xl2e|txt2e> <Ziel.pdf>

Layout: Liegt doku/briefkopf.pdf vor (Kopfbereich von Franks Briefbogen Office-Dev),
kommt er auf Seite 1. Ohne die Datei: eigener Kopf mit Produkt- und Firmenlogo auf
Seite 1. Folgeseiten ohne Kopf. Fußzeile auf jeder Seite mit Dokument, Version, Stand
und "Seite x von y".

Briefkopf aus einem neuen Briefbogen (PDF aus Word) erzeugen:
    python doku/anwenderhilfe_pdf.py --briefkopf <Briefbogen.pdf>
Das übernimmt nur den Kopfbereich (BRIEFKOPF_HOEHE); Absenderzeile, Datum und die
Fußzeile mit Bank und Steuernummer werden entfernt. Der vollständige Briefbogen
gehört nicht ins Repository (liegt im Projektordner pdf2e/logo).

Der Text wird bei jedem Paketbau neu erzeugt (vorlage/pakete.py). Ändert sich eine
Funktion, die Anwender betrifft, muss doku/anwenderhilfe.md mitgepflegt werden;
tests/anwenderhilfe_test.py meldet fehlende Blätter, Spalten, Vorgaben und Felder.
"""
import datetime
import io
import os
import re
import sys

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, CondPageBreak, Frame, ListFlowable, ListItem,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
QUELLE = os.path.join(ROOT, "doku", "anwenderhilfe.md")
BRIEFPAPIER = os.path.join(ROOT, "doku", "briefkopf.pdf")
LOGO_PRODUKT = os.path.join(ROOT, "assets", "pdf2e_logo.jpg")
LOGO_FIRMA = os.path.join(ROOT, "assets", "officedev_logo.jpg")
NAMEN = {"pdf2e": "PDF2E", "xl2e": "XL2E", "txt2e": "TXT2E"}

# Farben: mit Briefpapier die Farben von Office-Dev (Logo), sonst die von PDF2E
if os.path.exists(BRIEFPAPIER):
    BRAUN = colors.HexColor("#001E38")      # Überschriften (Navy aus dem Logo)
    KOPF = colors.HexColor("#2E75A1")       # Tabellenkopf (Blau aus dem Logo)
    HELL = colors.HexColor("#EEF4F9")
    LINIE = colors.HexColor("#C9DAE6")
else:
    BRAUN = KOPF = colors.HexColor("#7A4A12")
    HELL = colors.HexColor("#F6EFE6")
    LINIE = colors.HexColor("#D9C7B0")
GRAU = colors.HexColor("#666666")
MONOFARBE = "#1F4E6E" if os.path.exists(BRIEFPAPIER) else "#5A3608"
# Briefpapier: nur der Kopfbereich bis unter den Kontaktblock (pt von oben) wird übernommen.
# Absenderzeile, Datum und Fußzeile (Bank, Steuernummer) des Briefbogens entfallen.
BRIEFKOPF_HOEHE = 160


# ---------------------------------------------------------------- Schriften
def schriften():
    """Liberation Sans (metrisch wie Arial) einbetten, sonst DejaVu, sonst Helvetica."""
    kandidaten = [
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"),
        ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf", "C:/Windows/Fonts/consola.ttf"),
    ]
    for normal, fett, mono in kandidaten:
        if all(os.path.exists(p) for p in (normal, fett, mono)):
            pdfmetrics.registerFont(TTFont("Hilfe", normal))
            pdfmetrics.registerFont(TTFont("Hilfe-Fett", fett))
            pdfmetrics.registerFont(TTFont("Hilfe-Mono", mono))
            pdfmetrics.registerFontFamily("Hilfe", normal="Hilfe", bold="Hilfe-Fett",
                                          italic="Hilfe", boldItalic="Hilfe-Fett")
            return "Hilfe", "Hilfe-Fett", "Hilfe-Mono"
    return "Helvetica", "Helvetica-Bold", "Courier"


NORMAL, FETT, MONO = schriften()
S = {
    "titel": ParagraphStyle("titel", fontName=FETT, fontSize=20, leading=24, textColor=BRAUN, spaceAfter=2 * mm),
    "untertitel": ParagraphStyle("untertitel", fontName=NORMAL, fontSize=10, leading=13, textColor=GRAU, spaceAfter=6 * mm),
    "h2": ParagraphStyle("h2", fontName=FETT, fontSize=14, leading=17, textColor=BRAUN, spaceBefore=6 * mm, spaceAfter=2.5 * mm),
    "h3": ParagraphStyle("h3", fontName=FETT, fontSize=11.5, leading=14, textColor=BRAUN, spaceBefore=4 * mm, spaceAfter=1.5 * mm),
    "text": ParagraphStyle("text", fontName=NORMAL, fontSize=9.5, leading=13, spaceAfter=2 * mm, alignment=TA_LEFT),
    "zelle": ParagraphStyle("zelle", fontName=NORMAL, fontSize=8.5, leading=11),
    "kopfzelle": ParagraphStyle("kopfzelle", fontName=FETT, fontSize=8.5, leading=11, textColor=colors.white),
}


# ---------------------------------------------------------------- Quelle lesen
def version(prod):
    s = open(os.path.join(ROOT, "src", prod, "modProdukt.bas"), "rb").read().decode("utf-8", "replace")
    return re.search(r'TOOL_VERSION As String = "([^"]+)"', s)[1]


def quelltext(prod):
    """Kommentare entfernen, Produktabschnitte filtern, Platzhalter ersetzen."""
    text = open(QUELLE, encoding="utf-8").read()
    text = re.sub(r"\A\s*<!--.*?\n-->[ \t]*\n", "", text, flags=re.S)   # Kopfkommentar (endet mit Zeile "-->")
    zeilen, aktiv = [], True
    for z in text.splitlines():
        m = re.match(r"\s*<!--\s*nur\s+([\w ]+?)\s*-->\s*$", z)      # "nur xl2e txt2e" = mehrere Produkte
        if m:
            aktiv = prod in m.group(1).lower().split()
            continue
        if re.match(r"\s*<!--\s*ende\s*-->\s*$", z):
            aktiv = True
            continue
        if aktiv:
            zeilen.append(z)
    text = "\n".join(zeilen)
    for k, v in {"{PRODUKT}": NAMEN[prod], "{VERSION}": version(prod),
                 "{STAND}": datetime.date.today().strftime("%d.%m.%Y")}.items():
        text = text.replace(k, v)
    return text


def inline(s):
    """Markdown-Auszeichnung im Fließtext in ReportLab-Markup umsetzen."""
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    # Sternchen in Code-Spannen schützen (z. B. Beispiel für **fett** in Einstellungen)
    s = re.sub(r"`([^`]+)`", lambda m: f'<font face="{MONO}" color="{MONOFARBE}">{m.group(1).replace("*", "&#42;")}</font>', s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", s)
    return s


def bloecke(text):
    """Zerlegt den Text in (Art, Inhalt): h1, h2, h3, p, ul, ol, table."""
    out, zeilen, i = [], text.splitlines(), 0
    while i < len(zeilen):
        z = zeilen[i].rstrip()
        if not z.strip():
            i += 1
            continue
        m = re.match(r"(#{1,3})\s+(.*)", z)
        if m:
            out.append((f"h{len(m.group(1))}", m.group(2)))
            i += 1
        elif z.startswith("|"):
            tab = []
            while i < len(zeilen) and zeilen[i].startswith("|"):
                zellen = [c.strip() for c in zeilen[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{3,}:?", c) for c in zellen):
                    tab.append(zellen)
                i += 1
            out.append(("table", tab))
        elif re.match(r"- ", z):
            punkte = []
            while i < len(zeilen) and re.match(r"- ", zeilen[i]):
                punkte.append(zeilen[i][2:].strip())
                i += 1
            out.append(("ul", punkte))
        elif re.match(r"\d+\. ", z):
            punkte = []
            while i < len(zeilen) and re.match(r"\d+\. ", zeilen[i]):
                punkte.append(re.sub(r"^\d+\.\s+", "", zeilen[i]).strip())
                i += 1
            out.append(("ol", punkte))
        else:
            absatz = []
            while i < len(zeilen) and zeilen[i].strip() and not re.match(r"(#{1,3} |\||- |\d+\. )", zeilen[i]):
                absatz.append(zeilen[i].strip())
                i += 1
            out.append(("p", " ".join(absatz)))
    return out


# ---------------------------------------------------------------- Seitenaufbau
RAND = 23.5 * mm if os.path.exists(BRIEFPAPIER) else 20 * mm     # bündig mit dem Briefkopf
BREITE = A4[0] - 2 * RAND


def tabelle(zeilen):
    n = max(len(r) for r in zeilen)
    zeilen = [r + [""] * (n - len(r)) for r in zeilen]
    # Spaltenbreiten nach Textlänge, erste Spalte etwas bevorzugt, Mindestbreite 22 mm
    laengen = [max(len(r[j]) for r in zeilen) for j in range(n)]
    laengen = [min(max(l, 12), 70) for l in laengen]
    laengen[0] *= 1.15
    summe = sum(laengen)
    breiten = [max(22 * mm, BREITE * l / summe) for l in laengen]
    faktor = BREITE / sum(breiten)
    breiten = [b * faktor for b in breiten]
    daten = [[Paragraph(inline(c), S["kopfzelle"] if k == 0 else S["zelle"]) for c in r] for k, r in enumerate(zeilen)]
    t = Table(daten, colWidths=breiten, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), KOPF),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, HELL]),
        ("GRID", (0, 0), (-1, -1), 0.4, LINIE),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    return t


def liste(punkte, nummeriert):
    items = [ListItem(Paragraph(inline(p), S["text"]), leftIndent=6 * mm) for p in punkte]
    if nummeriert:
        return ListFlowable(items, bulletType="1", bulletFontName=FETT, bulletFontSize=9.5,
                            bulletColor=BRAUN, leftIndent=6 * mm)
    return ListFlowable(items, bulletType="bullet", start="•", bulletFontSize=9.5,
                        bulletColor=BRAUN, leftIndent=6 * mm)


def inhalt(prod):
    ver = version(prod)
    stand = datetime.date.today().strftime("%d.%m.%Y")
    story = []
    for art, wert in bloecke(quelltext(prod)):
        if art == "h1":
            story.append(Paragraph(inline(wert), S["titel"]))
            story.append(Paragraph(f"{NAMEN[prod]} {ver} · Stand {stand} · für Sachbearbeiter der Brauerei", S["untertitel"]))
        elif art in ("h2", "h3"):
            story.append(Paragraph(inline(wert), S[art]))
        elif art == "p":
            story.append(Paragraph(inline(wert), S["text"]))
        elif art == "ul":
            story.append(liste(wert, False))
        elif art == "ol":
            story.append(liste(wert, True))
        elif art == "table":
            story.append(tabelle(wert))
            story.append(Spacer(1, 3 * mm))
    # Überschriften nicht allein am Seitenende: vorher umbrechen, wenn weniger als 4 cm frei sind
    fertig = []
    for f in story:
        if isinstance(f, Paragraph) and f.style.name in ("h2", "h3"):
            fertig.append(CondPageBreak(40 * mm))
        fertig.append(f)
    return fertig


def briefkopf(quelle=BRIEFPAPIER):
    """Seite 1 des Briefbogens, beschnitten auf den Kopfbereich.

    Textblöcke unterhalb des Kopfbereichs (Absenderzeile, Datum, Bank, Steuernummer)
    werden entfernt, damit sie auch nicht unsichtbar im PDF stehen (Kopieren, Suche).
    Grafik außerhalb des Kopfbereichs blendet ein Beschneidungspfad aus.
    """
    from pypdf import PdfReader
    from pypdf.generic import ContentStream, NameObject
    leser = PdfReader(quelle)
    seite = leser.pages[0]
    breite, hoehe = float(seite.mediabox.width), float(seite.mediabox.height)
    grenze = hoehe - BRIEFKOPF_HOEHE
    inhalt = ContentStream(seite.get_contents(), leser)
    ops, block, im_text, behalten = [], [], False, True
    for args, op in inhalt.operations:
        if op == b"BT":
            im_text, block, behalten = True, [(args, op)], True
            continue
        if im_text:
            block.append((args, op))
            if op == b"Tm" and float(args[5]) < grenze:
                behalten = False
            if op == b"ET":
                im_text = False
                if behalten:
                    ops.extend(block)
            continue
        ops.append((args, op))
    inhalt.operations = ops
    roh = inhalt.get_data()
    clip = f"q 0 {grenze:.2f} {breite:.2f} {BRIEFKOPF_HOEHE:.2f} re W n\n".encode("ascii")
    inhalt.set_data(clip + roh + b"\nQ\n")
    seite[NameObject("/Contents")] = inhalt
    return seite


def bauen(prod, ziel):
    ver = version(prod)
    stand = datetime.date.today().strftime("%d.%m.%Y")
    mit_briefpapier = os.path.exists(BRIEFPAPIER)
    seiten = {"gesamt": 0}

    def kopf(c, doc):
        """Nur Seite 1: Briefkopf (aus doku/briefkopf.pdf, wird später darunter gelegt)
        bzw. eigener Kopf mit Logos."""
        c.saveState()
        w, h = A4
        if mit_briefpapier:
            # an der Stelle der Absenderzeile des Briefbogens: Titel der Hilfe
            c.setFont(FETT, 9)
            c.setFillColor(KOPF)
            c.drawString(RAND, h - 54 * mm, f"Anwenderhilfe {NAMEN[prod]}")
        else:
            x = RAND
            if prod == "pdf2e" and os.path.exists(LOGO_PRODUKT):      # eigenes XL2E-Logo gibt es noch nicht
                c.drawImage(LOGO_PRODUKT, RAND, h - 25 * mm, 14 * mm, 14 * mm, preserveAspectRatio=True)
                x = RAND + 17 * mm
            c.setFont(FETT, 11)
            c.setFillColor(BRAUN)
            c.drawString(x, h - 16.5 * mm, NAMEN[prod])
            c.setFont(NORMAL, 8.5)
            c.setFillColor(GRAU)
            c.drawString(x, h - 21 * mm, "Anwenderhilfe")
            if os.path.exists(LOGO_FIRMA):
                c.drawImage(LOGO_FIRMA, w - RAND - 14 * mm, h - 25 * mm, 14 * mm, 14 * mm, preserveAspectRatio=True)
            c.setStrokeColor(BRAUN)
            c.setLineWidth(0.8)
            c.line(RAND, h - 28 * mm, w - RAND, h - 28 * mm)
        c.restoreState()
        fuss(c, doc)

    def fuss(c, doc):
        """Jede Seite: Dokumentangaben links, Seite x von y rechts."""
        c.saveState()
        w = A4[0]
        c.setStrokeColor(LINIE if mit_briefpapier else BRAUN)
        c.setLineWidth(0.4)
        c.line(RAND, 17 * mm, w - RAND, 17 * mm)
        c.setFont(NORMAL, 7.5)
        c.setFillColor(GRAU)
        c.drawString(RAND, 12.5 * mm, f"Anwenderhilfe {NAMEN[prod]} {ver} · Stand {stand} · "
                                      "office & database development, Frank Hentzschel")
        gesamt = f" von {seiten['gesamt']}" if seiten["gesamt"] else ""
        c.drawRightString(w - RAND, 12.5 * mm, f"Seite {doc.page}{gesamt}")
        c.restoreState()

    def pdf_bauen():
        puffer = io.BytesIO()
        oben_erste = (62 if mit_briefpapier else 34) * mm
        oben_folge = 18 * mm
        doc = BaseDocTemplate(puffer, pagesize=A4, leftMargin=RAND, rightMargin=RAND,
                              topMargin=oben_folge, bottomMargin=24 * mm,
                              title=f"Anwenderhilfe {NAMEN[prod]} {ver}", author="Frank Hentzschel",
                              subject="Was trage ich wo ein? Stammdaten und Vorgaben je Empfänger")
        hoehe_erste = A4[1] - oben_erste - doc.bottomMargin
        erste = Frame(doc.leftMargin, doc.bottomMargin, doc.width, hoehe_erste, id="erste")
        folge = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="folge")
        doc.addPageTemplates([
            PageTemplate(id="erste", frames=[erste], onPage=kopf, autoNextPageTemplate="folge"),
            PageTemplate(id="folge", frames=[folge], onPage=fuss)])
        doc.build(inhalt(prod))
        return puffer, doc.page

    # Zweimal bauen: im ersten Lauf die Seitenzahl ermitteln ("Seite x von y")
    _, seiten["gesamt"] = pdf_bauen()
    puffer, _ = pdf_bauen()

    if not mit_briefpapier:
        with open(ziel, "wb") as f:
            f.write(puffer.getvalue())
        return ziel
    from pypdf import PdfReader, PdfWriter
    text = PdfReader(io.BytesIO(puffer.getvalue()))
    w = PdfWriter()
    for n, seite in enumerate(text.pages):
        if n == 0:                                    # Briefkopf nur auf Seite 1
            neu = w.add_blank_page(float(seite.mediabox.width), float(seite.mediabox.height))
            neu.merge_page(briefkopf())
            neu.merge_page(seite)
        else:
            w.add_page(seite)
    w.add_metadata({"/Title": f"Anwenderhilfe {NAMEN[prod]} {ver}", "/Author": "Frank Hentzschel"})
    with open(ziel, "wb") as f:
        w.write(f)
    return ziel


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--briefkopf":
        from pypdf import PdfWriter
        w = PdfWriter()
        w.add_page(briefkopf(sys.argv[2]))
        w.write(BRIEFPAPIER)
        sys.exit(print(BRIEFPAPIER))
    if len(sys.argv) != 3 or sys.argv[1] not in NAMEN:
        sys.exit(__doc__)
    print(bauen(sys.argv[1], sys.argv[2]))
