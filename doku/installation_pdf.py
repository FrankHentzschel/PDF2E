"""Erzeugt die Entwickler-Installationsanleitung als PDF zum Ausdrucken (nicht im ZIP).

Aufruf:  python doku/installation_pdf.py doku/installation.md <Ziel.pdf>
Nutzt Schriften, Farben und Tabellen aus doku/anwenderhilfe_pdf.py.
"""
import sys, os, re, io, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import anwenderhilfe_pdf as H
from reportlab.platypus import (BaseDocTemplate, Frame, PageTemplate, Paragraph, Spacer, ListFlowable,
                                ListItem, Preformatted, PageBreak, CondPageBreak, KeepTogether)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
pdfmetrics.registerFont(TTFont("Box", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"))
src, ziel = sys.argv[1], sys.argv[2]
text = open(src, encoding="utf-8").read()
text = re.sub(r"^Stand 05.12.2026.*?\n", "", text, flags=re.M)   # Untertitel kommt aus dem Kopf
S = H.S
pre = ParagraphStyle("pre", fontName=H.MONO, fontSize=8, leading=10.5, backColor=H.HELL,
                     borderPadding=4, leftIndent=4, spaceBefore=2*mm, spaceAfter=4*mm)
story = []
zeilen = text.splitlines(); i = 0; puffer = []
def flush():
    global puffer
    if puffer:
        for art, wert in H.bloecke("\n".join(puffer)):
            if art == "h1":
                story.append(Paragraph(H.inline(wert), S["titel"]))
                story.append(Paragraph("PDF2E 1.27.0 · Starter 1.1.0 · Stand 05.12.2026 · nur für den Entwickler", S["untertitel"]))
            elif art in ("h2", "h3"):
                if wert == "Checkliste": story.append(PageBreak())
                else: story.append(CondPageBreak(40*mm)); story.append(Paragraph(H.inline(wert), S[art]))
            elif art == "p": story.append(Paragraph(H.inline(wert), S["text"]))
            elif art == "ol":
                start = int(re.match(r"§(\d+)§", wert[0]).group(1))
                wert = [re.sub(r"^§\d+§", "", p) for p in wert]
                items = [ListItem(Paragraph(H.inline(p), S["text"]), leftIndent=6*mm) for p in wert]
                story.append(ListFlowable(items, bulletType="1", start=start, bulletFontName=H.FETT, bulletFontSize=9.5,
                                          bulletColor=H.BRAUN, leftIndent=6*mm))
            elif art == "table": story.append(H.tabelle(wert)); story.append(Spacer(1, 3*mm))
            elif art == "ul":
                if all(p.startswith("[ ]") for p in wert):
                    items = [ListItem(Paragraph(H.inline(p[3:].strip()), S["text"]), leftIndent=7*mm) for p in wert]
                    story.append(ListFlowable(items, bulletType="bullet", start="☐", bulletFontName="Box",
                                              bulletFontSize=12, bulletColor=H.BRAUN, leftIndent=7*mm))
                else:
                    story.append(H.liste(wert, False))
        puffer = []
while i < len(zeilen):
    z = zeilen[i]
    if z.startswith("```"):
        flush(); i += 1; block = []
        while not zeilen[i].startswith("```"):
            block.append(zeilen[i]); i += 1
        story.append(Preformatted("\n".join(block), pre)); i += 1; continue
    m = re.match(r"(\d+)\. (.*)", z)
    if m: z = f"{m.group(1)}. §{m.group(1)}§{m.group(2)}"
    puffer.append(z.lstrip() if z.startswith("   ") and z.lstrip()[:1] in "|-" or z.strip()=="Speichern." else z)
    i += 1
flush()
seiten = {"n": 0}
def fuss(c, doc):
    c.saveState(); w = A4[0]
    c.setStrokeColor(H.LINIE); c.setLineWidth(0.4); c.line(H.RAND, 17*mm, w-H.RAND, 17*mm)
    c.setFont(H.NORMAL, 7.5); c.setFillColor(H.GRAU)
    c.drawString(H.RAND, 12.5*mm, "PDF2E – Installationsanleitung neue Kunden · Stand 05.12.2026 · intern")
    c.drawRightString(w-H.RAND, 12.5*mm, f"Seite {doc.page}" + (f" von {seiten['n']}" if seiten["n"] else ""))
    c.restoreState()
def bauen():
    b = io.BytesIO()
    doc = BaseDocTemplate(b, pagesize=A4, leftMargin=H.RAND, rightMargin=H.RAND, topMargin=18*mm, bottomMargin=24*mm,
                          title="PDF2E – Installationsanleitung neue Kunden", author="Frank Hentzschel")
    doc.addPageTemplates([PageTemplate(frames=[Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height)], onPage=fuss)])
    import copy
    doc.build(copy.deepcopy(story)); return b, doc.page
_, seiten["n"] = bauen()
b, _ = bauen()
open(ziel, "wb").write(b.getvalue()); print(ziel, seiten["n"])
