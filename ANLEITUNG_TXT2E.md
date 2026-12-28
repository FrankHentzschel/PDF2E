# TXT2E 1.36.18 – BSI-Druckdateien (Spool) als E-Rechnung (ZUGFeRD)

Stand 06.12.2026. TXT2E ist das dritte Produkt neben PDF2E und XL2E, für Brauereien, deren BSI-Software Rechnungen nur auf einen Nadeldrucker ausgibt. Statt auf den Drucker schreibt BSI dann eine **Spool-Datei** (z. B. `L400_261127_09141191`, ohne Endung): Text in Codepage 437 mit Druckersteuerzeichen (ESC/P), Seiten durch Seitenvorschub getrennt, beliebig viele Rechnungen hintereinander.

Ablauf wie bei PDF2E und XL2E: Rechnung einlesen, prüfen, E-Rechnung erzeugen, E-Mail-Entwurf. Neu ist das **Stapelfenster** für Spool-Dateien mit mehreren Rechnungen. Es gibt bewusst keinen Massenversand: jede Rechnung wird einzeln geprüft, erzeugt und gemailt, bei Fehlern hält der Ablauf an.

> Die Einrichtung beim Kunden (Ordner, Starter, Backend, erster Start) beschreibt `doku/installation.md` im Repo; für TXT2E gilt sie sinngemäß mit `TXT2E.xlsm`, `Start.xlsm` (Produkt TXT2E) und `TXT2E_Daten.accdb`.

## Inhalt

| Datei | Zweck |
| --- | --- |
| `TXT2E.xlsx` | Arbeitsmappe ohne Makros, kundenneutral |
| `src/modProdukt.bas` | **nur TXT2E:** Name, Version, Dateiauswahl, PDF aus dem Rechnungstext |
| `src/modSpool.bas` | **nur TXT2E:** Spool-Datei lesen (CP437), Steuerzeichen entfernen, je Rechnung eine Textdatei |
| `src/modStapel.bas`, `src/frmStapel.frm`/`.frx` | **nur TXT2E:** Stapel (verborgenes Blatt „Stapel“) und Stapelfenster |
| `src/clsStapelListe.cls`, `src/modStapelKlasse.bas` | **nur TXT2E:** Doppelklick in der Liste (braucht den Verweis auf Common Controls; fehlt er, bleiben die Knöpfe) |
| `src/modParserBSI.bas` | Einlese-Vorlage, identisch mit PDF2E (Layout Flaschen/Liter) |
| übrige Dateien in `src/` | gemeinsame Module, identisch mit PDF2E und XL2E |
| `logo/` | Entwicklerlogo für das Info-Fenster |
| `starter/` | Starter-Mappe `Start.xlsx` (für alle Produkte) mit Modulen; nach dem Import einmal Alt+F8 > `StarterEinrichten` (Schaltflächen, fehlende Zeilen) |

## Einrichtung

1. `TXT2E.xlsx` öffnen und als **Excel-Arbeitsmappe mit Makros (.xlsm)** speichern.
2. VBA-Editor (Alt+F11) > *Extras > Verweise*: **SmartTools E-Rechnung-Bibliothek** und **Microsoft Windows Common Controls 6.0 (SP6)** anhaken (Letzteres für Ablagefenster und farbige Liste im Stapelfenster).
3. Mit VbaSync „Alle importieren“ aus `src` (ohne VbaSync: alle `.bas` und die Formulare `frmInfo`, `frmAblage`, `frmStapel` über *Datei > Datei importieren*, `DieseArbeitsmappe.doccls` von Hand einfügen). *Debuggen > Kompilieren*.
4. Stammdaten wie bei XL2E: Brauerei (inkl. Internet für den Text-Briefkopf), Bankkonten, Zahlungskonditionen.
5. Einstellungen:
   - **Eingangsordner**: Ordner, in den BSI die Spool-Dateien schreibt.
   - **Ausgabeordner**, **E-Rechnung-Adapter** `SMARTTOOLS`.
   - **Briefpapier Seite 1 (PDF)** und **Briefpapier Folgeseiten (PDF)** (empfohlen, ab 1.10.0): Briefpapier als PDF, siehe unten. Vorrang vor der Briefpapier-Vorlage.
   - **Briefpapier-Vorlage**: Excel-Vorlage `.xltx` mit dem Briefpapier als Kopfzeilen-Grafik, siehe unten. Leer = Briefkopf als Text aus den Stammdaten (Einstellungen **Briefkopf**, **Briefkopf-Logo**).
   - **Briefpapier-Ränder (mm)** (leer = 14;20;30;45) und **Briefpapier-Anschrift ab (mm)** (leer = 55): Lage des Rechnungstexts auf dem Briefpapier.
6. Alt+F8 > `TXT2E_Einrichten`. Legt die Schaltflächen *Spool einlesen*, *Prüfen*, *E-Rechnung erzeugen*, *E-Mail erstellen*, *Info* und zusätzlich **Stapel anzeigen** an (im Blatt Start und Rechnung).
7. Speichern, schließen, neu öffnen. *Einrichtung prüfen* ausführen.

Das Blatt **Stapel** (verborgen) und die Schaltfläche **Stapel anzeigen** legt der Code bei Bedarf selbst an.

## Briefpapier als PDF (empfohlen, ab 1.10.0)

Excel erzeugt nur den Rechnungstext, danach legt **qpdf** das Briefpapier-PDF darunter: Seite 1 unter die erste Seite, die Folgeseite unter alle weiteren. Die Lage hängt so nicht mehr vom Drucker, von der Excel-Version oder der Bildschirmskalierung ab (bei der Excel-Vorlage verschob Excel 2019 die Fußzeile), und das Briefpapier bleibt Vektorgrafik.

1. **Briefpapier-PDFs:** je Seite eine Datei, genau A4 (210 × 297 mm, ohne Beschnitt und Schnittmarken), RGB statt CMYK/Sonderfarben (sonst PDF/A-Fehler), Schriften eingebettet. Ablage z. B. `\\SERVER\TXT2E\Programm\Briefpapier_Seite1.pdf` und `…_Folgeseite.pdf`, Pfade in **Briefpapier Seite 1 (PDF)** und **Briefpapier Folgeseiten (PDF)** (leer = Folgeseiten ohne Briefpapier).
2. **qpdf** (kostenlos, Apache-2.0): https://github.com/qpdf/qpdf/releases, Datei `qpdf-<Version>-msvc64.zip` entpacken und als Ordner `qpdf` neben die Programmmappe legen (`C:\TXT2E\qpdf\bin\qpdf.exe`, den ganzen Ordner `bin` mit DLLs). Keine Installation; `Unblock-File` wie bei den anderen Dateien. Test: `C:\TXT2E\qpdf\bin\qpdf.exe --version`. Anderer Ort: Einstellung **qpdf-Pfad** (auch je Platz über den Starter, Bereich 2).
3. *Einrichtung prüfen* zeigt, ob Briefpapier-PDFs und qpdf gefunden werden.

Ränder und Anschrift wie bei der Excel-Vorlage (**Briefpapier-Ränder (mm)**, **Briefpapier-Anschrift ab (mm)**). Fehlt ein Briefpapier-PDF oder qpdf, fragt TXT2E: OK = weiter mit Briefpapier-Vorlage bzw. Briefkopf als Text, Abbrechen = abbrechen.

## Briefpapier als Excel-Vorlage

Die Spool-Datei ist für vorgedrucktes Papier gedacht. Für das PDF legt TXT2E den Rechnungstext (Courier New) in eine neue Mappe aus der Vorlage und exportiert sie als PDF.

Vorlage von Hand anlegen (einmalig):
1. Neue leere Mappe, *Seitenlayout > Seite einrichten*: A4 hoch, Ränder Kopf- und Fußzeile 0.
2. *Kopfzeile/Fußzeile*: **Erste Seite anders** anhaken. Erste Seite, Kopfzeile Mitte: Grafik `Briefpapier_Seite1.png`; übrige Seiten: `Briefpapier_Folgeseiten.png`. Beide Bilder sind A4 bei 300 dpi (2480 × 3508 Pixel). **Wichtig:** In *Grafik formatieren* bei beiden Bildern „Seitenverhältnis sperren“ ausschalten und Höhe **28,26 cm** (11,13"), Breite **20,48 cm** (8,06") eintragen. Excel zeichnet Kopfzeilenbilder beim PDF-Export 5,1 % höher und 2,5 % breiter; mit diesen Werten ergibt sich genau A4 (gemessen 06.12.2026, Excel 365). Bei 29,7 × 21 cm fehlt unten die Fußzeile.
3. Als **Excel-Vorlage (.xltx)** speichern, z. B. `\\SERVER\TXT2E\Briefpapier_Brauerei.xltx`, und den Pfad in **Briefpapier-Vorlage** eintragen.

Die PNG-Dateien liegen im Projektordner `txt2e/briefpapier/` (druckfeste Fassung mit Balken 5 mm vom Rand in `v2/`) (nicht im Repo, weil Bankverbindung und Steuernummer darauf stehen).

Seite 1: Die Zeile „An“ und die Leerzeilen in der Anschrift entfallen, der Einzug aus der Spool-Datei wird entfernt (Anschrift und Tabelle bündig am linken Rand); die erste Zeile der Anschrift steht bei „Briefpapier-Anschrift ab (mm)“. Folgeseiten: die Zeilen vor „Blatt:“ (wiederholte Anschrift) werden ausgeblendet. Zeilen, die breiter sind als der Platz, verkleinert TXT2E blockweise. Endet eine Seite mit „ÜBERTRAG:“ und passt der Rest der Folgeseite noch darauf, hängt TXT2E ihn an (ohne wiederholten Kopf und Übertrag). Lage zuerst mit dem Adapter `STUB` prüfen.

## Wie TXT2E die Spool-Datei aufteilt

- Lesen in Codepage 437, Druckersteuerung (ESC @, ESC E/F, ESC W, ESC x …) und übrige Steuerzeichen entfernen.
- Seiten am Seitenvorschub trennen; jede Seite mit Rechnungskopf (Kun-Nr./ILN, RE-Nr., Datum) gehört zu dieser Rechnungsnummer, Folgeseiten („Blatt: 2“) werden angehängt.
- Übersprungen (im Protokoll): Seiten mit dem Vermerk **Duplikat** und Seiten ohne Rechnungsnummer (z. B. Kopie für den Zentralregulierer).
- Je Rechnung entsteht `%TEMP%\TXT2E\<Spool-Datei>\RE_<Rechnungsnummer>.txt`. Diese Teildatei ist die Quelldatei im Blatt Rechnung (Doppelklick öffnet sie). Wird TEMP geleert, teilt TXT2E die Spool-Datei beim Laden neu auf.
- Kopf und Anschrift kommen aus dem Layout-Text: Kundennummer bzw. ILN-Kopf, Anschrift links oben (Mitgl.-Nr. wird ZR-Nummer), Lieferort aus „Wir lieferten an:“ mit ILN-Nr.

## Stapel

- **Eine Rechnung** in der Datei: Ablauf wie bei PDF2E.
- **Mehrere:** TXT2E liest und prüft alle vorab (wie der Selbsttest, ohne E-Rechnung), legt das Blatt Stapel an und öffnet das Stapelfenster. Die erste Rechnung steht im Blatt Rechnung.
- Den Stand je Rechnung (geprüft, E-Rechnung erzeugt, E-Mail erstellt, zurückgestellt) schreiben die gemeinsamen Module über `ProduktAufruf` (`StapelEingelesen`, `StapelErzeugt`, `StapelMail`); in PDF2E und XL2E bleiben diese Aufrufe ohne Wirkung.
- Offene Rechnungen bleiben über das Schließen der Mappe hinaus im Blatt Stapel; beim nächsten Start erscheint das Fenster wieder.
- Fehlt MSCOMCTL (ListView), zeigt das Fenster eine einfache Liste ohne Farben.

## Makros

| Makro | Zweck |
| --- | --- |
| `TXT2E_Start` | Startablauf (von der Starter-Mappe bzw. beim Öffnen) |
| `TXT2E_Einrichten` | Schaltflächen anlegen |
| `TXT2E_Stapel` | Stapelfenster anzeigen |
| `TXT2E_EinrichtungPruefen`, `TXT2E_DiagnoseExportieren`, `TXT2E_AblageDiagnose` | wie PDF2E |
| `TXT2E_Selbsttest` | Musterrechnungen-Ordner prüfen; dort die **aufgeteilten** Teildateien `RE_….txt` ablegen (eine ganze Spool-Datei liest der Selbsttest nur mit ihrer ersten Rechnung) |
| `TXT2E_Exportieren` | nur Entwicklung: Module exportieren |

## Grenzen (Stand 1.0.0)

- **Unsicher:** In Excel noch nicht getestet. Geprüft ist die Logik mit dem Python-Nachbau (`tests/spool_test.py`) an einer echten Spool-Datei mit 12 Rechnungen und einer erfundenen Musterdatei. Zu prüfen in Excel: Spaltenbreiten und Unicode-Zeichen im Stapelfenster, Lage des Texts auf dem Briefpapier, Umlaute in den Teildateien.
- Bekannt ist nur das Layout mit Spalten Flaschen/Liter. Andere BSI-Druck-Layouts brauchen eine Anpassung.
