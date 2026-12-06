"""Erzeugt die erfundene Spool-Musterdatei tests/spool/L400_muster (TXT2E-Tests).

Aufbau wie die BSI-Druckausgabe (ESC/P für Nadeldrucker, Codepage 437, CR LF,
Seitenvorschub FF oft direkt nach CR), Inhalt frei erfunden (keine Kundendaten):
  Seite 1-2  RE 2690001, Kopf "Kun-Nr.", Teilkästen, Skonto, ohne LEERGUT-KONTO
  Seite 3    Duplikat von Seite 1 (wird übersprungen)
  Seite 4    RE 2690002, Kopf "ILN-Nr." mit Lieferort, LEERGUT-KONTO mit STOCK,
             Rückvergütung und Skonto auf den ursprünglichen Warenwert
  Seite 5    Kopie für den Zentralregulierer ohne Rechnungsnummer (wird übersprungen)
  Seite 6    leer
Aufruf: python tests/spool/muster_erzeugen.py
"""
import os

ESC = "\x1b"
LINIE = "    " + "─" * 89
DOPPEL = "                                       " + "═" * 54
KURZ = "                                       " + "─" * 54
ANFANG = ESC + "@\x07 \x12" + ESC + "M " + ESC + "x\x00"          # Drucker-Reset, Schrift
SEITE = " \x12" + ESC + "M " + ESC + "x\x00"
RECHNUNG = "                                                 " + ESC + "r\x01  " + ESC + "E " + ESC + "w\x01 " + ESC + \
           "W\x01 R E C H N U N G " + ESC + "W\x00 " + ESC + "w\x00 " + ESC + "F " + ESC + "r\x00"


def kopf_kun(blatt="", duplikat=""):
    z = [""] * 11 + ["         An", "         Getränkemarkt Muster", "", "         Musterweg 1", "",
                     "         07999 Musterstadt", "", RECHNUNG + duplikat]
    z += ["                                                                   Blatt:    2"] if blatt else ["", ""]
    z += ["                                                    Kun-Nr.    Rech-Nr.           Datum",
          "                                                      10001     2690001       26.11.2026", "", "",
          "     ARTNR BEZEICHNUNG                  FASS/KA   FLASCHEN       LITER     PREIS   BETRAG EUR", LINIE]
    return z


def seite1(duplikat=""):
    return kopf_kun(duplikat=duplikat) + [
        "",
        "           Liefertag: 26.11.2026 Nr:    6490",
        "      8002 Muster Premium 15,5 l             3                 46,500     22,79       68,37",
        "       223 Muster Zitrone 20/0,5             1         10       5,000      8,23        4,12",
        "      1115 Apfelschorle                                10       5,000     10,59        5,30",
        "           20/0,5",
        "      6500 Muster Festbier 20/0,5           10        200     100,000     10,29      102,90",
        "           Leergutrückgabe:",
        "     99202 Fass 30,00 EU   15,5 Ltr.          1",
        LINIE,
        "           WARENWERT:                                          156,500                180,69",
        "",
        "           Skonto                  Ges. Vergütungssor       180,69 EU       2,00        3,61-",
        LINIE,
        "           NETTOWERT:                                                                 177,08",
        "           Es bestehen Vereinbarungen, aus denen sich nachträglich",
        "           Minderungen des Entgelts ergeben können.",
        LINIE,
        "           ÜBERTRAG:                                                                  177,08  "]


def seite2():
    return kopf_kun(blatt="2") + [
        "           ÜBERTRAG:                                                                  177,08",
        KURZ,
        "                                       Zwischensumme  (incl.      30,00- Pfand)       147,08",
        "                                     + 19,00 % MwSt   (auf       147,08 )              27,95",
        KURZ,
        "                                       RECHNUNGSBETRAG                       EUR      175,03  ",
        DOPPEL]


def seite_iln():
    return [""] * 11 + [
        "         An",
        "         Getränke Beispiel GmbH",
        "         Mitglieds-Nr. 4711",
        "         Postfach 12 34",
        "         99999 Beispielstadt",
        "",
        "         ILN-Nr.: 4000000000017                       R E C H N U N G",
        "         Rechnungsempänger-ILN",
        "                                                  Kunden-Nr.  Rechnung-Nr.  Rech.Datum",
        "         Wir lieferten an:                           20002      2690002     26.11.2026",
        "         Getränke Beispiel Filiale Nord",
        "",
        "         Nordstraße 5",
        "         98888  Nordheim",
        "         ILN-Nr.: 4000000000024",
        "     ARTNR BEZEICHNUNG                    Ka/Fa   Flaschen       Liter     PREIS   BETRAG EUR ",
        LINIE,
        "",
        "    282433 Liefertag: 26.11.2026 Nr:    6486     40002     ",
        "      6500 Muster Festbier 20/0,5           20        400     200,000     11,41      228,20",
        "      8000 Muster Premium 20/0,5            10        200     100,000     11,41      114,10",
        "           Leergutrückgabe:     ",
        "     99022 Kasten 20 x 0,15 EU               37        740",
        LINIE,
        "           WARENWERT:                                          300,000                342,30",
        "",
        "           Rückvergütung           Flaschenbier eigen      3,00000 hl      12,30       36,90-",
        "           Skonto                  Ges. Vergütungssor       342,30 EU       3,40       11,64-",
        "",
        LINIE,
        "           NETTOWERT:                                                                 293,76",
        LINIE,
        "      LEERGUT-KONTO:                       STOCK     ALTER     MENGE     MENGE     NEUER     MENGE     PFAND         PFAND  ",
        "                                                     SALDO LIEFERUNG    ZURÜCK     SALDO      DIFF.     SATZ        BETRAG  ",
        "      11 Flasche 0,15 EU                             88120       800       740     88180        60      0,15          9,00",
        "      22 Kasten 20 x 0,15 EU                          4406        40        37      4409         3      1,50          4,50",
        "     202 Fass 30,00 EU   1        7         4         6         5         2-    30,00       60,00-",
        KURZ,
        "                                       Zwischensumme  (incl.      46,50- Pfand)       247,26",
        "                                     + 19,00 % MwSt   (auf       247,26 )              46,98",
        KURZ,
        "                                       RECHNUNGSBETRAG                       EUR      294,24  ",
        DOPPEL]


def seite_regulierer():
    return [""] * 11 + ["         An", "         Einkaufsring Beispiel e.G.", "", "         Ringstraße 7", "",
                        "         90000 Ringstadt", "", RECHNUNG, "", "",
                        "                                                    Kun-Nr.    Rech-Nr.           Datum",
                        "                                                      30003                   26.11.2026", "",
                        "     ARTNR BEZEICHNUNG                  FASS/KA   FLASCHEN       LITER     PREIS   BETRAG EUR",
                        LINIE,
                        "      6500 Muster Festbier 20/0,5           20        400     200,000     11,41      228,20"]


def erzeugen():
    seiten = [seite1(), seite2(), seite1("  Duplikat"), seite_iln(), seite_regulierer(), []]
    teile = []
    for i, s in enumerate(seiten):
        teile.append((ANFANG if i == 0 else SEITE) + "\r\n" + "\r\n".join(s))
    # FF direkt nach CR (wie BSI), am Ende ein FF
    return ("\r\x0c".join(teile) + "\r\x0c").encode("cp437")


if __name__ == "__main__":
    ziel = os.path.join(os.path.dirname(os.path.abspath(__file__)), "L400_muster")
    open(ziel, "wb").write(erzeugen())
    print(ziel)
