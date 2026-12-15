"""Erzeugt erfundene Gutschriften (Treueaktion) als Excel-Textexport für tests/gutschrift_test.py.

muster_tab.txt  "Text (Tabstopp-getrennt)"  Windows-1252, Abzüge je Liter
muster_dos.txt  "Text (MS-DOS)"             Codepage 850, EUR-Zeichen als "?", Abzüge je Kasten, mit Gutschrift-Nr.
muster_uni.txt  "Unicode-Text"              UTF-16 LE mit BOM (Inhalt wie muster_tab)
Alle Namen und Nummern sind erfunden.
"""
import os

HIER = os.path.dirname(os.path.abspath(__file__))
KOPF = [
    "An\t\t\t\t\t",
    "Getränkemarkt Muster\t\t\t\t\t",
    "GmbH & Co. KG\t\t\t\t\t",
    "Musterweg 1\t\t\t\t\t",
    "1234 Musterstadt OT Beispiel\t\t\t\t\t",
    "\t\t\t\t\t",
    "\t\t\t\tMusterort, 30.11.2026\t",
    "\t\t\t\t\tSteuer - Nr.: 111/222/33333",
    "\t\t\t\t\tLieferdatum - Rechnungsdatum",
    "\t\t\t\t\t",
]
SCHLUSS = [
    "\t\t\t\t\t",
    "Es bestehen Vereinbarungen, aus denen sich nachträglich Minderungen des Entgelts\t\t\t\t\t",
    "ergeben können.\t\t\t\t\t",
    "\t\t\t\t\t",
    "Wir werden den o.g. Betrag auf Ihr Konto überweisen. \t\t\t\t\t",
    "\t\t\t\t\t",
    "Mit freundlichen Grüßen\t\t\t\t\t",
    "\t\t\t\t\t",
    "MUSTERBRAUEREI GmbH\t\t\t\t\t",
]
TAB = KOPF + [
    "Gutschrift für Abrechnung Gratisware aus Muster Treueaktion - November 2026\t\t\t\t\t",
    "\t\t\t\t\t",
    "Gutschrift Nr. \t\t\t\t\t",
    "\t\t\t\t\t",
    "Sehr geehrte Damen und Herren,\t\t\t\t\t",
    "\t\t\t\t\t",
    "Artikel\t\tKastenzahl\t\tPreis\tBetrag",
    "Muster Pils\t\t10 Ka.\t\t 10,29 € \t 102,90 € ",
    "Muster Hell\t\t20 Ka.\t\t 10,90 € \t 218,00 € ",
    "Muster Bock\t\t5 Ka.\t\t 11,40 € \t 57,00 € ",
    "Muster Zitrone\t\t0 Ka.\t\t 6,98 € \t -   € ",
    "Muster Pils 30 l \t\t0 Fa.\t\t 38,44 € \t -   € ",
    "Warenwert Flaschenbier\t350,00 Liter\t35 Ka.\t\t\t 377,90 € ",
    "Warenwert Fassbier\t0,00 Liter\t0 Fa.\t\t\t -   € ",
    "\t\t\t\t\t 377,90 € ",
    "\t\t\t\t\t",
    "./. Abholvergütung Flaschenbier\t\t350,00 Liter\t\t 0,02 € \t 7,00 € ",
    '"./. Großhandels- und Logistikvergütung Flaschenbier\n     (ausschließlich gültig für Bier)"\t\t350,00 Liter\t\t 0,01 € \t 3,50 € ',
    '"./. Rückvergütung Flaschenbier eigen \n    (ausgenommen ALIBI)"\t\t350,00 Liter\t\t 0,123 € \t 43,05 € ',
    "./. Rückvergütung Fassbier eigen\t\t0,00 Liter\t\t 0,143 € \t -   € ",
    "./. Skonto\t\t 377,90 € \t\t3,4%\t 12,85 € ",
    "Zwischensumme\t\t\t\t\t 311,50 € ",
    "+ 19 % MwSt\t\t\t\t\t 59,19 € ",
    "\t\t\t\t\t",
    "Gutschrift\t\t\t\t\t 370,69 € ",
] + SCHLUSS
DOS = KOPF[:5] + KOPF[6:] + [          # ohne Leerzeile nach der Anschrift (wie bei manchen Händlern)

    "Gutschrift für Abrechnung Treuepässe/Bonusaktion November 2026\t\t\t\t\t\t",
    "\t\t\t\t\t\t",
    "Gutschrift Nr. GS-2026-0007\t\t\t\t\t\t",
    "\t\t\t\t\t\t",
    "Artikel\t\t\tKastenzahl\t\tPreis\tBetrag",
    "Muster Pils\t\t\t20 Ka.\t\t 10,29 € \t 205,80 € ",
    "Muster Orange\t\t\t10 Ka.\t\t 6,98 € \t 69,80 € ",
    "Muster Cola \t\t\t0 Ka.\t\t 6,98 € \t -   € ",
    "Muster Tropic\t\t\t5 Ka.\t\t 6,98 € \t 34,90 € ",
    "\t\t\t\t\t\t",
    "Warenwert\t\t\t\t\t\t 310,50 € ",
    "./. Abholvergütung\t\t\t35 Ka.\t\t 0,93 € \t 32,55 € ",
    '"./. Großhandels- und Logistikvergütung\n    (ausschließlich gültig für Bier)"\t\t\t20 Ka.\t\t 0,10 € \t 2,00 € ',
    "./. Skonto\t\t\t 310,50 € \t\t2,0%\t 6,21 € ",
    "Zwischensumme\t\t\t\t\t\t 269,74 € ",
    "+ 19,00 % MwSt.\t\t\t\t\t\t 51,25 € ",
    "Gutschrift\t\t\t\t\t\t 320,99 € ",
] + SCHLUSS


def schreiben(name, zeilen, kodierung):
    text = "\r\n".join(zeilen) + "\r\n"
    if kodierung == "cp850":
        text = text.replace("€", "?")
    daten = text.encode(kodierung)
    if kodierung == "utf-16-le":
        daten = b"\xff\xfe" + daten
    open(os.path.join(HIER, name), "wb").write(daten)


if __name__ == "__main__":
    schreiben("muster_tab.txt", TAB, "cp1252")
    schreiben("muster_dos.txt", DOS, "cp850")
    schreiben("muster_uni.txt", TAB, "utf-16-le")
    print("Muster erzeugt in", HIER)
